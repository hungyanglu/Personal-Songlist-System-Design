"""
====================================================================================================
Integrated Music Analytics Dashboard Data Engine (dashboard_data_engine.py)
====================================================================================================
Primary Data Source: Microsoft SQL Server (.\SQLEXPRESS, Database: Songlist) via pyodbc.
Fallback: Local Excel workbooks in strictly READ-ONLY mode if SQL Server is unreachable.
"""

import glob
import math
import os
import threading
import numpy as np
import openpyxl
import pandas as pd
import pyodbc
from sklearn.neighbors import NearestNeighbors
from sklearn.preprocessing import StandardScaler

import advanced_song_analytics as asa

LOCK = threading.Lock()
SQL_CONN_STR = r"DRIVER={ODBC Driver 17 for SQL Server};SERVER=.\SQLEXPRESS;DATABASE=Songlist;Trusted_Connection=yes;"


def _parse_multi(val):
    if val is None or val == "" or val == "ALL":
        return []
    if isinstance(val, list):
        return [str(x).strip() for x in val if str(x).strip() and str(x).strip() != "ALL"]
    return [x.strip() for x in str(val).split("||") if x.strip() and x.strip() != "ALL"]


def _wrap_label(text, width=18):
    text = str(text)
    if len(text) <= width:
        return text
    parts = []
    while len(text) > width:
        parts.append(text[:width])
        text = text[width:]
    if text:
        parts.append(text)
    return "<br>".join(parts)


class DashboardEngine:
    def __init__(self):
        self.data_source = "SQL Server (Songlist)"
        self.reload_all()

    def _get_sql_conn(self):
        return pyodbc.connect(SQL_CONN_STR, timeout=5)

    def reload_all(self):
        with LOCK:
            sql_conn = None
            try:
                conn = self._get_sql_conn()
                self._load_from_sql(conn)
                sql_conn = conn
                self.data_source = "SQL Server (.\\SQLEXPRESS / Songlist)"
            except Exception as e:
                print(f"[WARN] SQL Server unavailable ({e}), falling back to Excel...")
                self._load_from_excel_fallback()
                self.data_source = "Excel Fallback (Read-Only)"

            self._postprocess_core_tables()
            self._load_supplementary_tables(sql_conn)
            if sql_conn is not None:
                try:
                    sql_conn.close()
                except Exception:
                    pass
            self._build_summary_tables()
            self._build_latest_month_trajectories()

    def _load_from_sql(self, conn):
        # 1. Step Score Table (live SQL view)
        df_step = pd.read_sql("SELECT * FROM dbo.[v_step_score_table]", conn)
        df_step = df_step.loc[:, ~df_step.columns.duplicated()].copy()
        df_step = df_step.rename(columns={"gerne": "genre"})
        df_step["song"] = df_step["song"].fillna("").astype(str).str.strip()
        df_step["singer"] = df_step["singer"].fillna("").astype(str).str.strip()
        df_step["country"] = df_step["country"].fillna("").astype(str).str.strip()
        df_step["language"] = df_step["language"].fillna("").astype(str).str.strip()
        df_step["genre"] = df_step["genre"].fillna("").astype(str).str.strip()
        df_step["group"] = df_step["group"].fillna("single").astype(str).str.strip()
        df_step["label"] = df_step["label"].fillna("").astype(str).str.strip()
        df_step["reward"] = pd.to_numeric(df_step["reward"], errors="coerce").fillna(0.0)
        df_step["relative_score"] = pd.to_numeric(df_step["relative_score"], errors="coerce").fillna(0.0)
        df_step["z_score"] = pd.to_numeric(df_step.get("Z Score"), errors="coerce")
        df_step["acc_rel_excel"] = pd.to_numeric(df_step.get("song_accumulated_score"), errors="coerce").fillna(0.0)
        self.df_songs = df_step

        # 2. Duo List
        df_duo = pd.read_sql("SELECT Name, Duo FROM dbo.[duo_list]", conn)
        duo_map = {}
        for _, r in df_duo.iterrows():
            if pd.notna(r["Name"]) and pd.notna(r["Duo"]):
                duo_map.setdefault(str(r["Duo"]).strip(), []).append(str(r["Name"]).strip())
        self.duo_map = duo_map

        # Nomination-only award entries (month = 14.0, award IS NULL) for exact SQL 次數 alignment
        try:
            self.df_award_noms = pd.read_sql(
                "SELECT a.[name] AS singer, a.[year], m.[number] AS month_number "
                "FROM dbo.[award_list] a INNER JOIN dbo.[month_number] m "
                "ON m.[year] = a.[year] AND m.[month] = 14.0 WHERE a.[award] IS NULL",
                conn,
            )
        except Exception:
            self.df_award_noms = pd.DataFrame()

        # 3. Historical Rankings Views (all 4 horizons)
        self.hist_singers = pd.read_sql("SELECT * FROM dbo.[v_historical_singer_ranking]", conn)
        self.hist_songs = pd.read_sql("SELECT * FROM dbo.[v_historical_song_ranking]", conn)
        self.hist_types = pd.read_sql("SELECT * FROM dbo.[v_historical_genre_ranking]", conn)
        self.hist_countries = pd.read_sql("SELECT * FROM dbo.[v_historical_country_ranking]", conn)

        # 4. Awards & HOF from SQL
        self.hof_singers = pd.read_sql("SELECT * FROM dbo.[v_hall_of_fame_singer]", conn).fillna("").to_dict("records")
        self.hof_songs = pd.read_sql("SELECT * FROM dbo.[v_hall_of_fame_song]", conn).fillna("").to_dict("records")
        self.hof_candidates = pd.read_sql("SELECT * FROM dbo.[v_hall_of_fame_singer_qualifiers]", conn).fillna("").to_dict("records")
        self.special_awards = pd.read_sql("SELECT * FROM dbo.[special_award]", conn).fillna("").to_dict("records")

        self.awards_monthly = pd.read_sql("SELECT * FROM dbo.[v_award_monthly_outstanding_song] ORDER BY [年] DESC, [月] DESC", conn).fillna("").to_dict("records")
        self.awards_special_contrib = pd.read_sql("SELECT * FROM dbo.[v_award_special_contribution]", conn).fillna("").to_dict("records")

        # Annual & Semi-Annual Awards
        annual_frames = []
        for cat, vw in [
            ("Best Outstanding Song", "v_award_most_outstanding_song"),
            ("Best Song", "v_award_best_song"),
            ("Semi-Annual Best Song", "v_award_half_year_best_song"),
            ("Best Rookie", "v_award_best_rookie"),
            ("Most Improved Singer", "v_award_progress_award"),
            ("Best Singer", "v_award_best_singer"),
        ]:
            try:
                dfa = pd.read_sql(f"SELECT * FROM dbo.[{vw}]", conn).fillna("")
                dfa.insert(0, "Category", cat)
                annual_frames.append(dfa)
            except Exception:
                pass
        if annual_frames:
            df_ann = pd.concat(annual_frames, ignore_index=True).fillna("")
            sort_cols = [c for c in ["Category", "年分", "年", "年度", "期別", "label"] if c in df_ann.columns]
            if sort_cols:
                df_ann = df_ann.sort_values(sort_cols)
            self.awards_annual = df_ann.to_dict("records")
        else:
            self.awards_annual = []

        # Nominees (with real column names from SQL views!)
        nom_frames = []
        for cat, vw in [("Best Rookie Nominee", "v_award_rookie_nominees"), ("Best Singer Nominee", "v_award_mvp_nominees")]:
            try:
                dfn = pd.read_sql(f"SELECT * FROM dbo.[{vw}]", conn).fillna("")
                dfn.insert(0, "Category", cat)
                nom_frames.append(dfn)
            except Exception:
                pass
        if nom_frames:
            df_nom = pd.concat(nom_frames, ignore_index=True).fillna("")
            scols = [c for c in ["Category", "年", "年分"] if c in df_nom.columns]
            if scols:
                df_nom = df_nom.sort_values(scols)
            self.awards_nominees = df_nom.to_dict("records")
        else:
            self.awards_nominees = []

        # Load precomputed ML/Survival sheets (still from Excel as these are Python ML outputs)
        self._load_ml_excel_outputs()

    def _load_ml_excel_outputs(self):
        self.adv_shock = pd.read_excel("advanced_song_analytics.xlsx", sheet_name="天才震撼(Genius_Shock)")
        self.adv_song_ci = pd.read_excel("advanced_song_analytics.xlsx", sheet_name="歌曲診斷(CI_song)")
        self.adv_singer_ci = pd.read_excel("advanced_song_analytics.xlsx", sheet_name="歌手診斷(CI_singer)")
        self.adv_km = pd.read_excel("advanced_song_analytics.xlsx", sheet_name="歌曲生存分析(KM)")
        xl_adv = pd.ExcelFile("advanced_song_analytics.xlsx")
        fc_sheet = next((s for s in xl_adv.sheet_names if "歌曲生存預測" in s), "2026年10月歌曲生存預測")
        self.adv_forecast = pd.read_excel(xl_adv, sheet_name=fc_sheet)
        self.adv_clusters = pd.read_excel(xl_adv, sheet_name="歌手分群與KNN")
        self.quad_df = pd.read_excel("singer_quadrant_positions.xlsx")
        gap_candidates = sorted(glob.glob("gap_dormant_survival_*.xlsx"))
        gap_file = "gap_dormant_survival_latest.xlsx" if os.path.exists("gap_dormant_survival_latest.xlsx") else (
            gap_candidates[-1] if gap_candidates else "gap_dormant_survival_2026_10.xlsx"
        )
        self.gap_df = pd.read_excel(gap_file) if os.path.exists(gap_file) else pd.DataFrame()

    def _load_from_excel_fallback(self):
        df_songs, _, duo_map = asa.load_data("musik original grade calculation.xlsx", "duo list(dimension).xlsx")
        wb_m = openpyxl.load_workbook("musik original grade calculation.xlsx", read_only=True, data_only=True)
        ws_step = wb_m["逐步積分表"]
        extra_rows = []
        for r in list(ws_step.iter_rows(values_only=True))[1:]:
            if not r or r[0] is None:
                continue
            extra_rows.append({
                "reward": float(r[14]) if len(r) > 14 and isinstance(r[14], (int, float)) else 0.0,
                "acc_rel_excel": float(r[15]) if len(r) > 15 and isinstance(r[15], (int, float)) else 0.0,
                "group": str(r[19]).strip() if len(r) > 19 and r[19] else "single",
                "z_score": float(r[24]) if len(r) > 24 and isinstance(r[24], (int, float)) else np.nan,
            })
        wb_m.close()
        df_extra = pd.DataFrame(extra_rows)
        for col in df_extra.columns:
            df_songs[col] = df_extra[col].values[:len(df_songs)]
        df_songs["song"] = df_songs["song"].fillna("").astype(str).str.strip()
        self.df_songs = df_songs
        self.duo_map = duo_map

        # Load nomination-only award entries from award list(dimension).xlsx + month-number(dimension).xlsx
        try:
            mn_df = pd.read_excel("month-number(dimension).xlsx")
            mn14 = dict(zip(mn_df[mn_df["Month"] == 14]["Year"].astype(int), mn_df[mn_df["Month"] == 14]["number"].astype(float)))
            aw_df = pd.read_excel("award list(dimension).xlsx")
            nom_sub = aw_df[aw_df["award"].isna() | (aw_df["award"].astype(str).str.strip() == "")].copy()
            nom_rows = []
            for r in nom_sub.itertuples():
                yr = int(r.year)
                if yr in mn14:
                    nom_rows.append({"singer": str(r.name).strip(), "year": yr, "month_number": int(mn14[yr])})
            self.df_award_noms = pd.DataFrame(nom_rows)
        except Exception:
            self.df_award_noms = pd.DataFrame()

        # Load Historical Rankings from historical_rankings.xlsx (all 4 horizons)
        self.hist_singers, self.hist_songs, self.hist_types, self.hist_countries = self._load_hist_from_excel()

        # Load Awards & Hall of Fame from Excel workbooks
        self._load_awards_hof_from_excel()

        # Load ML Excel outputs
        self._load_ml_excel_outputs()

    def _load_hist_from_excel(self):
        hist_singers_frames, hist_songs_frames, hist_types_frames, hist_countries_frames = [], [], [], []
        try:
            wb = openpyxl.load_workbook("historical_rankings.xlsx", read_only=True, data_only=True)
            # Helper to extract side-by-side horizon blocks from a sheet where row 2 has headers
            def _extract_blocks(sheet_name, start_col_name):
                ws = wb[sheet_name]
                rows = list(ws.iter_rows(values_only=True))
                if len(rows) < 3:
                    return pd.DataFrame()
                hdr = list(rows[1])
                starts = [i for i, v in enumerate(hdr) if str(v).strip() == start_col_name]
                frames = []
                for h_idx, sc in enumerate(starts[:4], 1):
                    ec = starts[h_idx] if h_idx < len(starts) else len(hdr)
                    cols = [str(hdr[c]).strip() if hdr[c] is not None else f"col_{c}" for c in range(sc, ec)]
                    # trim trailing blank columns
                    while cols and cols[-1].startswith("col_"):
                        cols.pop()
                    width = len(cols)
                    recs = []
                    for r in rows[2:]:
                        if sc >= len(r) or r[sc] is None or str(r[sc]).strip() == "":
                            continue
                        vals = [r[sc + j] if (sc + j) < len(r) else None for j in range(width)]
                        d = {"horizon_id": h_idx}
                        seen_c = {}
                        for cname, val in zip(cols, vals):
                            if cname in seen_c:
                                seen_c[cname] += 1
                                d[f"{cname}_{seen_c[cname]}"] = val
                            else:
                                seen_c[cname] = 0
                                d[cname] = val
                        recs.append(d)
                    if recs:
                        frames.append(pd.DataFrame(recs))
                return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()

            df_hs = _extract_blocks("歷史歌手排名", "名次")
            df_hsg = _extract_blocks("歷史歌曲排名", "名次")
            df_ht = _extract_blocks("歷史風格排名", "排名")
            df_hc = _extract_blocks("歷史國家排名", "排名")
            wb.close()
            for col_c in ["名次", "次數", "出現月份", "傳唱", "百大歌曲數"]:
                if col_c in df_hs.columns:
                    df_hs[col_c] = pd.to_numeric(df_hs[col_c], errors="coerce").fillna(0).astype(int)
            for col_c in ["獎懲", "影響力", "積分"]:
                if col_c in df_hs.columns:
                    df_hs[col_c] = pd.to_numeric(df_hs[col_c], errors="coerce").fillna(0.0)
            for col_c in ["名次", "次數(含最佳歌曲)", "傳唱"]:
                if col_c in df_hsg.columns:
                    df_hsg[col_c] = pd.to_numeric(df_hsg[col_c], errors="coerce").fillna(0).astype(int)
            for col_c in ["累積積分", "總分"]:
                if col_c in df_hsg.columns:
                    df_hsg[col_c] = pd.to_numeric(df_hsg[col_c], errors="coerce").fillna(0.0)
            for df_g in (df_ht, df_hc):
                for col_c in ["排名", "歌手數", "歌曲數", "百大歌曲數"]:
                    if col_c in df_g.columns:
                        df_g[col_c] = pd.to_numeric(df_g[col_c], errors="coerce").fillna(0).astype(int)
                for col_c in ["積分", "總分", "影響力"]:
                    if col_c in df_g.columns:
                        df_g[col_c] = pd.to_numeric(df_g[col_c], errors="coerce").fillna(0.0)
            return df_hs, df_hsg, df_ht, df_hc
        except Exception as e:
            print(f"[WARN] Could not parse historical_rankings.xlsx: {e}")
            return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    def _load_awards_hof_from_excel(self):
        self.hof_singers, self.hof_songs, self.hof_candidates = [], [], []
        self.special_awards, self.awards_monthly, self.awards_special_contrib = [], [], []
        self.awards_annual, self.awards_nominees = [], []
        try:
            wb_h = openpyxl.load_workbook("hall_of_fame.xlsx", read_only=True, data_only=True)
            ws1 = wb_h["名人堂"]
            rows1 = list(ws1.iter_rows(values_only=True))
            if len(rows1) > 2:
                # Singers in cols 0..9, Songs in cols 11..21
                h_sg = [str(x).strip() if x is not None else "" for x in rows1[1][:10]]
                for r in rows1[2:]:
                    if r[0] is not None and str(r[0]).strip() != "":
                        self.hof_singers.append({h_sg[i]: ("" if r[i] is None else r[i]) for i in range(min(10, len(r))) if h_sg[i]})
                if len(rows1[1]) >= 23:
                    h_so = [str(x).strip() if x is not None else "" for x in rows1[1][12:23]]
                    for r in rows1[2:]:
                        if len(r) > 12 and r[12] is not None and str(r[12]).strip() != "":
                            self.hof_songs.append({h_so[i]: ("" if r[12 + i] is None else r[12 + i]) for i in range(min(11, len(r) - 12)) if h_so[i]})
            ws2 = wb_h["名人堂候選資格"]
            rows2 = list(ws2.iter_rows(values_only=True))
            if len(rows2) > 2:
                hc_hdr = [str(x).strip() if x is not None else "" for x in rows2[1]]
                for r in rows2[2:]:
                    if not r or r[0] is None or str(r[0]).startswith("【"):
                        if r and r[0] and str(r[0]).startswith("【"):
                            break
                        continue
                    self.hof_candidates.append({hc_hdr[i]: ("" if r[i] is None else r[i]) for i in range(min(len(hc_hdr), len(r))) if hc_hdr[i]})
            wb_h.close()
        except Exception as e:
            print(f"[WARN] Could not parse hall_of_fame.xlsx: {e}")

        try:
            self.special_awards = pd.read_excel("special award(dimension).xlsx").fillna("").to_dict("records")
        except Exception:
            pass

        try:
            wb_a = openpyxl.load_workbook("award_summary.xlsx", read_only=True, data_only=True)
            ws_a = wb_a["獎項整理"]
            rows_a = list(ws_a.iter_rows(values_only=True))
            wb_a.close()
            if len(rows_a) > 1:
                hdr_a = [str(x).strip() if x is not None else "" for x in rows_a[0]]
                # Monthly champions: cols 0..4 (年, 月, 歌曲, 歌手, 次數)
                for r in rows_a[1:]:
                    if len(r) >= 5 and r[0] is not None and str(r[0]).strip() != "":
                        self.awards_monthly.append({"年": r[0], "月": r[1], "歌曲": r[2] or "", "歌手": r[3] or "", "次數": r[4] or ""})
                self.awards_monthly.sort(key=lambda x: (int(x["年"]) if str(x["年"]).isdigit() else 0, float(x["月"]) if str(x["月"]).replace(".", "", 1).isdigit() else 0), reverse=True)
                # Special contribution: cols 6..9 (歌手, 歌曲, 年分, 獎項)
                for r in rows_a[1:]:
                    if len(r) >= 10 and r[6] is not None and str(r[6]).strip() != "":
                        self.awards_special_contrib.append({"歌手": r[6], "歌曲": r[7] or "", "年分": r[8] or "", "獎項": r[9] or ""})
                # Annual awards blocks dynamically parsed by header labels
                def _find_col(label):
                    for idx, h in enumerate(hdr_a):
                        if h == label:
                            return idx
                    return None
                c_most = _find_col("最優秀歌曲")
                if c_most is not None:
                    for r in rows_a[1:]:
                        if len(r) > c_most + 1 and r[c_most]:
                            self.awards_annual.append({"Category": "Best Outstanding Song", "獎項": r[c_most], "歌曲": r[c_most + 1] or ""})
                c_best = _find_col("最佳歌曲")
                if c_best is not None:
                    for r in rows_a[1:]:
                        if len(r) > c_best + 3 and r[c_best]:
                            self.awards_annual.append({"Category": "Best Song", "獎項": r[c_best], "歌手": r[c_best + 1] or "", "歌曲": r[c_best + 2] or "", "積分": r[c_best + 3] if r[c_best + 3] is not None else ""})
                c_hy = _find_col("半年最佳歌曲")
                if c_hy is not None:
                    for r in rows_a[1:]:
                        if len(r) > c_hy + 1 and r[c_hy]:
                            self.awards_annual.append({"Category": "Semi-Annual Best Song", "獎項": r[c_hy], "歌曲": r[c_hy + 1] or ""})
                c_rk = _find_col("最佳新秀")
                if c_rk is not None:
                    for r in rows_a[1:]:
                        if len(r) > c_rk + 2 and r[c_rk]:
                            self.awards_annual.append({"Category": "Best Rookie", "獎項": r[c_rk], "歌手": r[c_rk + 1] or "", "分數": r[c_rk + 2] if r[c_rk + 2] is not None else ""})
                c_pr = _find_col("進步獎")
                if c_pr is not None:
                    for r in rows_a[1:]:
                        if len(r) > c_pr + 2 and r[c_pr]:
                            self.awards_annual.append({"Category": "Most Improved Singer", "獎項": r[c_pr], "歌手": r[c_pr + 1] or "", "前一年分數": r[c_pr + 2] if r[c_pr + 2] is not None else ""})
                c_bs = _find_col("最佳歌手")
                if c_bs is not None:
                    for r in rows_a[1:]:
                        if len(r) > c_bs + 2 and r[c_bs]:
                            self.awards_annual.append({"Category": "Best Singer", "獎項": r[c_bs], "歌手": r[c_bs + 1] or "", "分數": r[c_bs + 2] if r[c_bs + 2] is not None else ""})
                # Nominees directly from award list(dimension).xlsx
                aw_df = pd.read_excel("award list(dimension).xlsx").fillna("")
                for _, rr in aw_df.iterrows():
                    item = str(rr.get("item", "")).strip()
                    if item in ("rookie", "MVP"):
                        self.awards_nominees.append({
                            "Category": "Best Rookie Nominee" if item == "rookie" else "Best Singer Nominee",
                            "年分": rr.get("year", ""),
                            "歌手": str(rr.get("name", "")).strip(),
                            "獲獎": str(rr.get("award", "")).strip(),
                        })
        except Exception as e:
            print(f"[WARN] Could not parse award_summary.xlsx: {e}")

    def _load_supplementary_tables(self, sql_conn=None):
        """Load Tab 6 Supplementary Information datasets: monthly details, song_info, year_distribution."""
        # 1. Monthly Details (from SQL v_singer_score_monthly_details or singer score each month.xlsx)
        df_md = pd.DataFrame()
        if sql_conn is not None:
            try:
                df_md = pd.read_sql("SELECT * FROM dbo.[v_singer_score_monthly_details]", sql_conn)
            except Exception:
                df_md = pd.DataFrame()
        if df_md.empty and os.path.exists("singer score each month.xlsx"):
            try:
                df_md = pd.read_excel("singer score each month.xlsx", sheet_name="monthly details")
            except Exception as e:
                print(f"[WARN] Could not read monthly details: {e}")
        if not df_md.empty:
            df_md["Singer"] = df_md["Singer"].fillna("").astype(str).str.strip()
            df_md["Year"] = pd.to_numeric(df_md["Year"], errors="coerce").fillna(0).astype(int)
            df_md["Month"] = pd.to_numeric(df_md["Month"], errors="coerce").fillna(0.0)
            df_md["Month Number"] = pd.to_numeric(df_md["Month Number"], errors="coerce").fillna(0.0)
            df_md["Singer Score"] = pd.to_numeric(df_md["Singer Score"], errors="coerce").fillna(0.0)
            df_md["Monthly Relative Score"] = pd.to_numeric(df_md["Monthly Relative Score"], errors="coerce").fillna(0.0)
            df_md["Accumulated Relative Score"] = pd.to_numeric(df_md["Accumulated Relative Score"], errors="coerce").fillna(0.0)
            df_md["Advancement Condition"] = pd.to_numeric(df_md.get("Advancement Condition"), errors="coerce")
            # Attach singer metadata (country, language, genre, group)
            s_meta = {}
            if hasattr(self, "df_singers") and not self.df_singers.empty:
                s_meta = self.df_singers.groupby("singer")[["country", "language", "genre", "group"]].first().to_dict("index")
            if os.path.exists("singer list(dimension).xlsx"):
                try:
                    sl_df = pd.read_excel("singer list(dimension).xlsx")
                    for _, sr in sl_df.iterrows():
                        sn = str(sr.iloc[1]).strip() if pd.notna(sr.iloc[1]) else ""
                        if sn and sn not in s_meta:
                            s_meta[sn] = {
                                "country": str(sr.iloc[3]).strip() if len(sr) > 3 and pd.notna(sr.iloc[3]) else "",
                                "language": str(sr.iloc[4]).strip() if len(sr) > 4 and pd.notna(sr.iloc[4]) else "",
                                "genre": str(sr.iloc[5]).strip() if len(sr) > 5 and pd.notna(sr.iloc[5]) else "",
                                "group": str(sr.iloc[6]).strip() if len(sr) > 6 and pd.notna(sr.iloc[6]) else "single",
                            }
                except Exception:
                    pass
            df_md["country"] = df_md["Singer"].map(lambda s: s_meta.get(s, {}).get("country", ""))
            df_md["language"] = df_md["Singer"].map(lambda s: s_meta.get(s, {}).get("language", ""))
            df_md["genre"] = df_md["Singer"].map(lambda s: s_meta.get(s, {}).get("genre", ""))
            df_md["group"] = df_md["Singer"].map(lambda s: s_meta.get(s, {}).get("group", "single"))
            df_md["ym"] = df_md.apply(
                lambda r: f"{int(r['Year'])}/{int(r['Month']):02d}" if (1 <= r["Month"] <= 12 and r["Month"] % 1 == 0) else f"{int(r['Year'])}/{r['Month']:g}",
                axis=1,
            )
        self.df_monthly_details = df_md

        # 2. Song Info (from SQL v_song_info* or song_info.xlsx)
        self.song_info_main = pd.DataFrame()
        self.song_info_by_app_year = []
        self.song_info_by_rel_year = []
        loaded_si = False
        if sql_conn is not None:
            try:
                self.song_info_main = pd.read_sql("SELECT * FROM dbo.[v_song_info]", sql_conn)
                self.song_info_by_app_year = pd.read_sql("SELECT * FROM dbo.[v_song_info_by_appearance_year] ORDER BY [年分]", sql_conn).round(2).fillna("").to_dict("records")
                self.song_info_by_rel_year = pd.read_sql("SELECT * FROM dbo.[v_song_info_by_release_year] ORDER BY [年分] DESC", sql_conn).fillna("").to_dict("records")
                loaded_si = not self.song_info_main.empty
            except Exception:
                loaded_si = False
        if not loaded_si and os.path.exists("song_info.xlsx"):
            try:
                wb_si = openpyxl.load_workbook("song_info.xlsx", read_only=True, data_only=True)
                ws_si = wb_si.active
                rows_si = list(ws_si.iter_rows(values_only=True))
                wb_si.close()
                if len(rows_si) > 1:
                    hdr = rows_si[0]
                    main_cols = [str(hdr[i]).strip() for i in range(24)]
                    main_recs, app_recs, rel_recs = [], [], []
                    for r in rows_si[1:]:
                        if r and r[0] is not None and str(r[0]).strip() != "":
                            rec = {}
                            for i, cn in enumerate(main_cols):
                                val = r[i] if i < len(r) else None
                                if isinstance(val, float):
                                    val = round(val, 2)
                                rec[cn] = "" if val is None else val
                            main_recs.append(rec)
                        if len(r) > 29 and r[25] is not None and str(r[25]).strip() != "":
                            app_recs.append({
                                "年分": r[25],
                                "年分差": round(float(r[26]), 2) if isinstance(r[26], (int, float)) else r[26],
                                "排名": round(float(r[27]), 2) if isinstance(r[27], (int, float)) else r[27],
                                "傳唱": int(r[28]) if isinstance(r[28], (int, float)) else r[28],
                                "總分": round(float(r[29]), 2) if isinstance(r[29], (int, float)) else r[29],
                            })
                        if len(r) > 32 and r[31] is not None and str(r[31]).strip() != "":
                            rel_recs.append({"年分": r[31], "歌曲數": int(r[32]) if isinstance(r[32], (int, float)) else r[32]})
                    self.song_info_main = pd.DataFrame(main_recs)
                    self.song_info_by_app_year = app_recs
                    self.song_info_by_rel_year = rel_recs
            except Exception as e:
                print(f"[WARN] Could not parse song_info.xlsx: {e}")

        # 3. Year Distribution — compute directly from core df_songs & df_singers (exact SQL view logic, zero stale Excel cache!)
        self.year_dist = self._compute_year_distribution()

    def _compute_year_distribution(self):
        langs = ["English", "Chinese", "Spanish", "Japanese", "German", "French", "Portuguese", "Italian", "Dutch"]
        countries = ["US", "Taiwan", "England", "China", "Germany", "Japan", "Canada", "Australia", "Colombia", "Sweden", "France", "Portugal", "Netherland"]
        df_s = self.df_songs
        df_sg = self.df_singers
        years = sorted(set(int(y) for y in df_s["year"].dropna().unique()) | set(range(2011, int(df_s["year"].max()) + 1)))

        def _build_table(year_cat_counts, cats, include_others=True):
            all_cols = list(cats) + (["Others"] if include_others else [])
            counts_rows = []
            pct_rows = []
            tot_by_c = {c: 0 for c in all_cols}
            grand_tot = 0
            for y in years:
                cm = year_cat_counts.get(y, {})
                row_c = {"年分": int(y)}
                yt = 0
                for c in all_cols:
                    v = int(cm.get(c, 0))
                    row_c[c] = v
                    tot_by_c[c] += v
                    yt += v
                row_c["Total"] = yt
                grand_tot += yt
                counts_rows.append(row_c)

                row_p = {"年分": int(y)}
                for c in all_cols:
                    row_p[c] = round((row_c[c] / yt) * 100.0, 2) if yt > 0 else 0.0
                row_p["Total"] = 100.0 if yt > 0 else 0.0
                pct_rows.append(row_p)

            tot_row = {"年分": "總和"}
            for c in all_cols:
                tot_row[c] = tot_by_c[c]
            tot_row["Total"] = grand_tot
            return {"counts": [tot_row] + counts_rows, "pcts": pct_rows, "categories": all_cols}

        # 1. Song Appearances by Language (label is blank or '月')
        app_map = {}
        df_app = df_s[df_s["label"].fillna("").astype(str).str.strip().isin(["", "月"])]
        for r in df_app.itertuples():
            yr = int(r.year)
            lg = str(r.language).strip() if pd.notna(r.language) else ""
            cat = lg if lg in langs else "Others"
            app_map.setdefault(yr, {})
            app_map[yr][cat] = app_map[yr].get(cat, 0) + 1

        # 2. Unique Songs by Language (per year, unique (singer, song))
        sng_map = {}
        df_u_songs = df_s[df_s["song"].astype(str).str.strip() != ""].drop_duplicates(subset=["year", "singer", "song"])
        for r in df_u_songs.itertuples():
            yr = int(r.year)
            lg = str(r.language).strip() if pd.notna(r.language) else ""
            cat = lg if lg in langs else "Others"
            sng_map.setdefault(yr, {})
            sng_map[yr][cat] = sng_map[yr].get(cat, 0) + 1

        # 3 & 4. Unique Singers by Language & Country (per year, duo-expanded)
        sl_map, sc_map = {}, {}
        df_u_sings = df_sg.drop_duplicates(subset=["year", "singer"])
        for r in df_u_sings.itertuples():
            yr = int(r.year)
            lg = str(r.language).strip() if pd.notna(r.language) else ""
            ct = str(r.country).strip() if pd.notna(r.country) else ""
            l_cat = lg if lg in langs else "Others"
            c_cat = ct if ct in countries else "Others"
            sl_map.setdefault(yr, {})
            sl_map[yr][l_cat] = sl_map[yr].get(l_cat, 0) + 1
            sc_map.setdefault(yr, {})
            sc_map[yr][c_cat] = sc_map[yr].get(c_cat, 0) + 1

        return {
            "appearances_by_lang": _build_table(app_map, langs, include_others=True),
            "songs_by_lang": _build_table(sng_map, langs, include_others=True),
            "singers_by_lang": _build_table(sl_map, langs, include_others=True),
            "singers_by_country": _build_table(sc_map, countries, include_others=True),
        }

    def _postprocess_core_tables(self):
        df_songs = self.df_songs
        # Canonicalize (singer, song) case-insensitively to match SQL Server CI collation (e.g. "All falls down" -> "all falls down")
        canon_map = {}
        df_sorted_tmp = df_songs.sort_values(["month_number"])
        for r in df_sorted_tmp.itertuples():
            s_val, sg_val = str(r.singer).strip(), str(r.song).strip()
            if sg_val:
                ck = (s_val.lower(), sg_val.lower())
                if ck not in canon_map:
                    canon_map[ck] = (s_val, sg_val)
        def _canon_pair(r):
            s_val, sg_val = str(r["singer"]).strip(), str(r["song"]).strip()
            if sg_val and (s_val.lower(), sg_val.lower()) in canon_map:
                return canon_map[(s_val.lower(), sg_val.lower())]
            return (s_val, sg_val)
        if canon_map:
            pairs = df_songs.apply(_canon_pair, axis=1)
            df_songs["singer"] = [p[0] for p in pairs]
            df_songs["song"] = [p[1] for p in pairs]

        df_songs["type"] = df_songs["language"].astype(str) + "-" + df_songs["genre"].astype(str)
        df_songs["is_formal"] = (df_songs["month"] >= 1) & (df_songs["month"] <= 12) & (df_songs["month"] % 1 == 0)
        df_songs["ym"] = df_songs.apply(
            lambda r: f"{int(r['year'])}/{int(r['month']):02d}" if r["is_formal"] else f"{int(r['year'])}/{r['month']:g}",
            axis=1
        )
        df_songs["cal_ym"] = df_songs["year"].astype(int) * 12 + df_songs["month"].astype(int)
        # 4-decimal precise relative score: 15 * norm.cdf(z_score) when label is empty
        df_songs["relative_score_4d"] = df_songs.apply(
            lambda r: round(15.0 * 0.5 * (1.0 + math.erf(float(r["z_score"]) / math.sqrt(2.0))), 4) if (str(r["label"]).strip() == "" and pd.notna(r.get("z_score"))) else round(float(r["relative_score"]), 4),
            axis=1
        )

        exp_rows = []
        for rd in df_songs.to_dict("records"):
            s = rd["singer"]
            if s in self.duo_map:
                for mem in self.duo_map[s]:
                    mr = dict(rd)
                    mr["singer"] = mem
                    exp_rows.append(mr)
            else:
                exp_rows.append(rd)
        self.df_singers = pd.DataFrame(exp_rows)
        if hasattr(self, "df_award_noms") and not self.df_award_noms.empty:
            s_meta = self.df_singers.groupby("singer")[["country", "language", "genre", "group", "type"]].first().to_dict("index")
            nom_rows = []
            for nr in self.df_award_noms.itertuples():
                sn = str(nr.singer).strip()
                mt = s_meta.get(sn, {"country": "", "language": "", "genre": "", "group": "single", "type": ""})
                nom_rows.append({
                    "singer": sn, "song": "", "month_number": int(nr.month_number),
                    "year": int(nr.year), "month": 14.0, "ym": f"{int(nr.year)}/14",
                    "cal_ym": int(nr.year) * 12 + 14, "is_formal": False,
                    "reward": 0.0, "relative_score": 0.0, "relative_score_4d": 0.0,
                    "z_score": np.nan, "acc_rel_excel": 0.0, "label": "年",
                    "original_score": np.nan, "singer_score": np.nan, "lyrics": np.nan,
                    "melody": np.nan, "memory": np.nan, "feeling": np.nan,
                    "country": mt["country"], "language": mt["language"],
                    "genre": mt["genre"], "group": mt["group"], "type": mt["type"],
                })
            if nom_rows:
                self.df_singers = pd.concat([self.df_singers, pd.DataFrame(nom_rows)], ignore_index=True)
        self.df_songs_only = df_songs[df_songs["song"] != ""].copy()
        self.max_month = int(df_songs["month_number"].max())
        reg_months = sorted(df_songs[df_songs["is_formal"]]["month_number"].unique().tolist())
        self.max_regular_month = int(reg_months[-1]) if reg_months else self.max_month
        self.song_first_m = (
            self.df_songs_only[self.df_songs_only["is_formal"]]
            .sort_values("month_number")
            .groupby(["singer", "song"])["month_number"]
            .first()
            .to_dict()
        )

    def _compute_song_metrics(self, sub_df):
        sub_df = sub_df[sub_df["song"] != ""]
        if sub_df.empty:
            return pd.DataFrame(columns=["singer", "song", "appearances", "accumulated_rel", "virality", "total_score"])
        rows = []
        for (s_name, sg_name), grp in sub_df.groupby(["singer", "song"]):
            g = grp.sort_values("month_number")
            acc_rel = round(float(g["relative_score"].sum()), 2)
            app_cnt = int(len(g))
            mult, prev_cal, prev_mn, run_start, spread, total_sc = 1, None, None, 0, 0, 0.0
            for r in g.itertuples():
                if r.is_formal:
                    if prev_cal is not None and (r.cal_ym - prev_cal) > 12:
                        mult += 1
                    if prev_mn is None or (r.month_number - prev_mn) > 5.0:
                        run_start += 1
                    spread += run_start
                    prev_cal, prev_mn = r.cal_ym, r.month_number
                total_sc += float(r.relative_score) * (mult if r.is_formal else 1)
            rows.append({
                "singer": s_name, "song": sg_name, "appearances": app_cnt,
                "accumulated_rel": acc_rel, "virality": int(spread), "total_score": round(total_sc, 2)
            })
        return pd.DataFrame(rows).sort_values(["total_score", "accumulated_rel"], ascending=[False, False]).reset_index(drop=True)

    def _compute_singer_metrics(self, sub_df_s):
        if sub_df_s.empty:
            return pd.DataFrame(columns=["singer", "appearances", "reward", "virality", "influence", "points"])
        rows = []
        for s_name, grp in sub_df_s.groupby("singer"):
            times = int(len(grp))
            reward = round(float(grp["reward"].sum()), 2)
            pts = 0.0
            for _, sg_grp in grp.groupby("song"):
                g_s = sg_grp.sort_values("month_number")
                mult, prev_cal = 1, None
                for r in g_s.itertuples():
                    if r.is_formal and r.song != "":
                        if prev_cal is not None and (r.cal_ym - prev_cal) > 12:
                            mult += 1
                        prev_cal = r.cal_ym
                    pts += float(r.relative_score) * (mult if r.is_formal else 1)
            formal_rows = grp[(grp["is_formal"]) & (grp["song"] != "")]
            if formal_rows.empty:
                vir = 0
            else:
                ak_by_m = formal_rows.groupby("month_number").size().to_dict()
                ao, vir_sum, prev_m = 0, 0, None
                for m in sorted(ak_by_m.keys()):
                    if prev_m is None or (m - prev_m) > 5:
                        ao += 1
                    vir_sum += ao + int(ak_by_m[m])
                    prev_m = m
                vir = vir_sum - 1
            inf = round(0.3 * times + 0.7 * reward + vir, 2)
            rows.append({"singer": s_name, "appearances": times, "reward": reward, "virality": int(vir), "influence": inf, "points": round(pts, 2)})
        return pd.DataFrame(rows).sort_values(["influence", "points"], ascending=[False, False]).reset_index(drop=True)

    def _compute_group_metrics(self, sub_df, col):
        sub_songs = sub_df[sub_df["song"] != ""]
        if sub_songs.empty:
            return pd.DataFrame(columns=[col, "reward", "total_score", "num_singers", "num_songs", "influence"])
        song_m = self._compute_song_metrics(sub_songs)
        song_meta = sub_songs.groupby(["singer", "song"])[col].first().reset_index()
        sm_merged = song_m.merge(song_meta, on=["singer", "song"], how="left")
        rew_by_grp = sub_df.groupby(col)["reward"].sum().to_dict()
        singers_by_grp = sub_songs.groupby(col)["singer"].nunique().to_dict()
        songs_by_grp = sm_merged[sm_merged["total_score"] > 0].groupby(col)["song"].count().to_dict()
        tot_by_grp = sm_merged.groupby(col)["total_score"].sum().to_dict()
        rows = [{
            col: gn, "reward": round(float(rew_by_grp.get(gn, 0.0)), 2),
            "total_score": round(float(tot_by_grp.get(gn, 0.0)), 2),
            "num_singers": int(singers_by_grp.get(gn, 0)), "num_songs": int(songs_by_grp.get(gn, 0))
        } for gn in sorted(sub_songs[col].unique())]
        g = pd.DataFrame(rows)
        g["influence"] = (
            (g["num_songs"] / max(g["num_songs"].max(), 1)) * 40.0
            + (g["num_singers"] / max(g["num_singers"].max(), 1)) * 30.0
            + (g["reward"] / max(g["reward"].max(), 1e-6)) * 20.0
            + (g["total_score"] / max(g["total_score"].max(), 1e-6)) * 10.0
        )
        return g.sort_values("influence", ascending=False).round(2).reset_index(drop=True)

    def _get_sql_5p_block(self, period_label):
        h_map = {"Historical": 1, "After 2015/9": 2, "After 2020/9": 3, "After 2023/6": 4}
        if period_label not in h_map or "horizon_id" not in self.hist_songs.columns:
            return None
        hid = h_map[period_label]
        sg = self.hist_songs[self.hist_songs["horizon_id"] == hid].sort_values("名次").head(20)
        sn = self.hist_singers[self.hist_singers["horizon_id"] == hid].sort_values("名次").head(20)
        tp = self.hist_types[self.hist_types["horizon_id"] == hid].sort_values("排名").head(10)
        ct = self.hist_countries[self.hist_countries["horizon_id"] == hid].sort_values("排名").head(10)
        return {
            "songs": [{"rank": int(r["名次"]), "singer": r["歌手"], "song": r["歌曲"], "appearances": int(r["次數(含最佳歌曲)"]), "accumulated_rel": round(float(r["累積積分"]), 2), "virality": int(r["傳唱"]), "total_score": round(float(r["總分"]), 2)} for _, r in sg.iterrows()],
            "singers": [{"rank": int(r["名次"]), "singer": r["歌手"], "appearances": int(r["次數"]), "reward": round(float(r["獎懲"]), 2), "virality": int(r["傳唱"]), "influence": round(float(r["影響力"]), 2), "points": round(float(r["積分"]), 2)} for _, r in sn.iterrows()],
            "types": [{"rank": int(r["排名"]), "type": r["類型"], "reward": round(float(r["積分"]), 2), "total_score": round(float(r["總分"]), 2), "num_singers": int(r["歌手數"]), "num_songs": int(r["歌曲數"]), "influence": round(float(r["影響力"]), 2)} for _, r in tp.iterrows()],
            "countries": [{"rank": int(r["排名"]), "country": r["國家"], "reward": round(float(r["積分"]), 2), "total_score": round(float(r["總分"]), 2), "num_singers": int(r["歌手數"]), "num_songs": int(r["歌曲數"]), "influence": round(float(r["影響力"]), 2)} for _, r in ct.iterrows()],
        }

    def _build_summary_tables(self):
        df = self.df_songs_only
        df_s = self.df_singers
        hs1 = self.hist_singers[self.hist_singers["horizon_id"] == 1] if "horizon_id" in self.hist_singers.columns else self.hist_singers
        hsg1 = self.hist_songs[self.hist_songs["horizon_id"] == 1] if "horizon_id" in self.hist_songs.columns else self.hist_songs
        ht1 = self.hist_types[self.hist_types["horizon_id"] == 1] if "horizon_id" in self.hist_types.columns else self.hist_types
        hc1 = self.hist_countries[self.hist_countries["horizon_id"] == 1] if "horizon_id" in self.hist_countries.columns else self.hist_countries

        hs_map = {str(r["歌手"]).strip(): {"hist_rank": int(r["名次"]), "nominate_count": int(r["次數"]), "reward_sum": float(r["獎懲"]), "influence": float(r["影響力"]), "points": float(r["積分"]), "appear_months": int(r["出現月份"]), "virality": int(r["傳唱"]), "top100": int(r["百大歌曲數"])} for _, r in hs1.iterrows() if pd.notna(r.get("歌手"))}
        song_hist_map = {(str(r["歌手"]).strip(), str(r["歌曲"]).strip()): {"hist_rank": int(r["名次"]), "total_score": float(r["總分"]), "virality": int(r["傳唱"])} for _, r in hsg1.iterrows() if pd.notna(r.get("歌手")) and pd.notna(r.get("歌曲"))}
        top100_set = {(str(r["歌手"]).strip(), str(r["歌曲"]).strip()) for _, r in hsg1.head(100).iterrows() if pd.notna(r.get("歌手")) and pd.notna(r.get("歌曲"))}

        ci_singer_map = self.adv_singer_ci.set_index("singer").to_dict("index")
        clust_map = self.adv_clusters.set_index("singer").to_dict("index")
        ci_song_map = self.adv_song_ci.set_index(["singer", "song"]).to_dict("index")

        singer_rows = []
        for s_name, grp in df_s.groupby("singer"):
            grp_songs = grp[grp["song"] != ""]
            if grp_songs.empty or pd.isna(grp_songs["original_score"].mean()) or float(grp_songs["original_score"].mean()) <= 0:
                continue
            hm, cm, clm = hs_map.get(s_name, {}), ci_singer_map.get(s_name, {}), clust_map.get(s_name, {})
            first_idx, last_idx = grp["month_number"].idxmin(), grp["month_number"].idxmax()
            singer_rows.append({
                "historical_rank": hm.get("hist_rank", 9999), "singer": s_name,
                "num_songs": int(grp_songs["song"].nunique()), "total_appearance": int(len(grp_songs)),
                "nominate_times": hm.get("nominate_count", len(grp_songs)),
                "reward": round(hm.get("reward_sum", float(grp["reward"].sum())), 2),
                "influence": round(hm.get("influence", 0.0), 2),
                "avg_singer": round(float(grp_songs["singer_score"].mean()), 2) if not grp_songs.empty else 0.0,
                "avg_lyrics": round(float(grp_songs["lyrics"].mean()), 2) if not grp_songs.empty else 0.0,
                "avg_melody": round(float(grp_songs["melody"].mean()), 2) if not grp_songs.empty else 0.0,
                "avg_memory": round(float(grp_songs["memory"].mean()), 2) if not grp_songs.empty else 0.0,
                "avg_feeling": round(float(grp_songs["feeling"].mean()), 2) if not grp_songs.empty else 0.0,
                "avg_original": round(float(grp_songs["original_score"].mean()), 2) if not grp_songs.empty else 0.0,
                "avg_relative": round(float(grp_songs["relative_score"].mean()), 2) if not grp_songs.empty else 0.0,
                "accumulated_relative_score": round(float(grp["relative_score"].sum()), 2),
                "nearest_singer": clm.get("nearest_peer_veteran", "-"),
                "ci": round(float(cm.get("ci_singer", 0.0)), 4),
                "kmeans_type": clm.get("archetype", "-"), "knn_peer_type": clm.get("peer_archetype", "-"),
                "country": grp["country"].mode().iloc[0] if not grp["country"].mode().empty else "",
                "language": grp["language"].mode().iloc[0] if not grp["language"].mode().empty else "",
                "genre": grp["genre"].mode().iloc[0] if not grp["genre"].mode().empty else "",
                "group": grp["group"].mode().iloc[0] if not grp["group"].mode().empty else "single",
                "type": grp["type"].mode().iloc[0] if not grp["type"].mode().empty else "",
                "appear_months": hm.get("appear_months", int(grp["month_number"].nunique())),
                "first_appearance": grp.loc[first_idx, "ym"], "latest_appearance": grp.loc[last_idx, "ym"],
                "virality": hm.get("virality", 0), "num_top100_songs": int(hm.get("top100", 0)),
            })
        self.summary_singers = pd.DataFrame(singer_rows).sort_values("historical_rank").reset_index(drop=True)

        fc_map = self.adv_forecast.set_index(["singer", "song"]).to_dict("index")
        gap_map = self.gap_df.set_index(["singer", "song"]).to_dict("index")
        ep_counts = {}
        for (s_name, sg_name), grp in df.groupby(["singer", "song"]):
            ms = sorted(grp["month_number"].unique())
            ep_counts[(s_name, sg_name)] = 1 + sum(1 for i in range(1, len(ms)) if ms[i] - ms[i - 1] > 12)

        song_rows = []
        for (s_name, sg_name), grp in df.groupby(["singer", "song"]):
            if str(sg_name).strip() == "" or str(sg_name).strip() == str(s_name).strip():
                continue
            avg_orig_val = grp["original_score"].mean()
            if pd.isna(avg_orig_val) or float(avg_orig_val) <= 0:
                continue
            shm, csm = song_hist_map.get((s_name, sg_name), {}), ci_song_map.get((s_name, sg_name), {})
            first_idx, last_idx = grp["month_number"].idxmin(), grp["month_number"].idxmax()
            obs_dur = int(grp["month_number"].max()) - int(grp["month_number"].min()) + 1
            acc_rel = round(float(grp["relative_score"].sum()), 2)
            h_rank = shm.get("hist_rank", len(df) + 1)
            if (s_name, sg_name) in fc_map:
                f = fc_map[(s_name, sg_name)]
                p1 = float(f.get("p_survive_1m", f.get("p_survive_next_month_2026_11", 0.0)))
                p3 = float(f.get("p_survive_3m", f.get("p_survive_3months_2027_01", 0.0)))
                p6 = float(f.get("p_survive_6m", f.get("p_survive_6months_2027_04", 0.0)))
                p_app_1m, p_app_12m = round(p1 * 0.80, 4), round(min(1.0, p1 + 0.05), 4)
                exp_life, exp_rel, exp_rank = float(f["cond_expected_total_lifespan"]), float(f["expected_total_rel_score"]), int(f["expected_historical_rank"])
            elif (s_name, sg_name) in gap_map:
                g = gap_map[(s_name, sg_name)]
                p1, p3, p6 = float(g["p_survive_next_month_k1"]), float(g["p_survive_3months_k3"]), float(g["p_survive_6months_k6"])
                p_app_1m, p_app_12m = float(g["p_immediate_appear_next_month"]), float(g["p_appear_within_12m"])
                exp_life, exp_rel, exp_rank = float(g["expected_total_lifespan"]), float(g["expected_total_rel_score"]), h_rank
            else:
                p1, p3, p6, p_app_1m, p_app_12m = 0.0, 0.0, 0.0, 0.0, 0.0
                exp_life, exp_rel, exp_rank = float(obs_dur), acc_rel, h_rank

            song_rows.append({
                "historical_rank": h_rank, "singer": s_name, "song": sg_name, "total_appearance": len(grp),
                "avg_singer": round(float(grp["singer_score"].mean()), 2), "avg_lyrics": round(float(grp["lyrics"].mean()), 2),
                "avg_melody": round(float(grp["melody"].mean()), 2), "avg_memory": round(float(grp["memory"].mean()), 2),
                "avg_feeling": round(float(grp["feeling"].mean()), 2), "avg_original": round(float(grp["original_score"].mean()), 2),
                "avg_relative": round(float(grp["relative_score"].mean()), 2), "accumulated_relative_score": acc_rel,
                "total_score": round(shm.get("total_score", acc_rel), 2), "ci": round(float(csm.get("ci_song", 0.0)), 4),
                "p_surv_1m": round(p1, 4), "p_surv_3m": round(p3, 4), "p_surv_6m": round(p6, 4),
                "p_appear_1m": round(p_app_1m, 4), "p_appear_12m": round(p_app_12m, 4),
                "country": grp["country"].iloc[0], "language": grp["language"].iloc[0],
                "genre": grp["genre"].iloc[0], "group": grp["group"].iloc[0], "type": grp["type"].iloc[0],
                "first_appearance": grp.loc[first_idx, "ym"], "latest_appearance": grp.loc[last_idx, "ym"],
                "expected_lifespan": round(exp_life, 2), "expected_relative_score": round(exp_rel, 2),
                "expected_historical_rank": int(exp_rank), "virality": shm.get("virality", 0),
                "retrieval_times": ep_counts[(s_name, sg_name)], "is_top100": 1 if (s_name, sg_name) in top100_set else 0,
            })
        self.summary_songs = pd.DataFrame(song_rows).sort_values("historical_rank").reset_index(drop=True)

        def build_group_summary(col, hist_df, name_col):
            h_map = {str(r[name_col]).strip(): {
                "hist_rank": int(r["排名"]), "rewards": round(float(r["積分"]), 2),
                "total_score": round(float(r["總分"]), 2), "num_singers": int(r["歌手數"]),
                "num_songs": int(r["歌曲數"]), "influence": round(float(r["影響力"]), 2), "top100": int(r["百大歌曲數"])
            } for _, r in hist_df.iterrows() if pd.notna(r.get(name_col))}
            rows = []
            for g_name, grp in df.groupby(col):
                hm = h_map.get(g_name, {})
                first_idx, last_idx = grp["month_number"].idxmin(), grp["month_number"].idxmax()
                rows.append({
                    col: g_name, "historical_rank": hm.get("hist_rank", 999), "influence": hm.get("influence", 0.0),
                    "accumulated_rewards": hm.get("rewards", 0.0), "total_score": hm.get("total_score", 0.0),
                    "num_songs": hm.get("num_songs", int(grp[["singer", "song"]].drop_duplicates().shape[0])),
                    "num_singers": hm.get("num_singers", int(grp["singer"].nunique())),
                    "first_appearance": grp.loc[first_idx, "ym"], "latest_appearance": grp.loc[last_idx, "ym"],
                    "num_top100_songs": hm.get("top100", 0),
                })
            return pd.DataFrame(rows).sort_values("historical_rank").reset_index(drop=True)

        self.summary_countries = build_group_summary("country", hc1, "國家")
        self.summary_types = build_group_summary("type", ht1, "類型")

        # Build point-in-time song-month details (Year, Month granularity, only months where song appeared)
        self._build_point_in_time_song_details()

    def _build_point_in_time_song_details(self):
        valid_songs_set = set(zip(self.summary_songs["singer"], self.summary_songs["song"]))
        df_sub = self.df_songs_only[self.df_songs_only["month_number"] <= self.max_regular_month].copy()
        df_sub = df_sub[df_sub.apply(lambda r: (r["singer"], r["song"]) in valid_songs_set, axis=1)]
        song_ci_map = dict(zip(zip(self.adv_song_ci["singer"], self.adv_song_ci["song"]), self.adv_song_ci["ci_song"]))
        df_ep, feat_cols = asa.segment_song_lifecycle_episodes(df_sub, song_ci_map, max_month=self.max_regular_month)
        ep_lookup = asa.build_episode_score_lookup(df_sub)
        h_global, n_global = asa.compute_global_smoothed_hazard(df_ep, max_tau=self.max_regular_month)

        scaler = StandardScaler()
        X_ep = scaler.fit_transform(df_ep[feat_cols].values)
        knn = NearestNeighbors(n_neighbors=min(70, len(df_ep)), metric="euclidean").fit(X_ep)
        m_ym_map = dict(zip(self.df_songs["month_number"], self.df_songs["ym"]))

        # Index episodes by (singer, song)
        ep_by_song = {}
        for idx, er in df_ep.iterrows():
            ep_by_song.setdefault((er["singer"], er["song"]), []).append((idx, er))

        # Single chronological pass over all song rows (including 6.5/13/14) to get exact point-in-time rank & scores at each formal month
        all_formal_ms = sorted(df_sub[df_sub["is_formal"]]["month_number"].unique().tolist())
        df_all_sg = self.df_songs_only[self.df_songs_only["month_number"] <= self.max_regular_month].sort_values("month_number")
        state = {}  # (singer, song) -> {mult, prev_cal, prev_mn, run_start, spread, tot, acc, app}
        rows_by_m = {}
        for r in df_all_sg.itertuples():
            rows_by_m.setdefault(int(r.month_number) if r.is_formal else r.month_number, []).append(r)

        pit_rows = []
        pit_traj = {}
        for mn in sorted(rows_by_m.keys()):
            for r in rows_by_m[mn]:
                k = (r.singer, r.song)
                st = state.setdefault(k, {"mult": 1, "prev_cal": None, "prev_mn": None, "run_start": 0, "spread": 0, "tot": 0.0, "acc": 0.0, "app": 0})
                if r.is_formal:
                    if st["prev_cal"] is not None and (r.cal_ym - st["prev_cal"]) > 12:
                        st["mult"] += 1
                    if st["prev_mn"] is None or (r.month_number - st["prev_mn"]) > 5:
                        st["run_start"] += 1
                    st["spread"] += st["run_start"]
                    st["prev_cal"] = r.cal_ym
                    st["prev_mn"] = r.month_number
                st["app"] += 1
                st["acc"] += float(r.relative_score)
                st["tot"] += float(r.relative_score) * (st["mult"] if r.is_formal else 1)

            if mn in all_formal_ms:
                # Rank all active-to-date songs at month mn
                ranked = sorted(state.items(), key=lambda kv: (kv[1]["tot"], kv[1]["acc"]), reverse=True)
                rank_at_m = {kv[0]: i + 1 for i, kv in enumerate(ranked)}
                sim_scores = {kv[0]: kv[1]["tot"] for kv in ranked}
                month_entries = []

                for r in rows_by_m[mn]:
                    if not r.is_formal or (r.singer, r.song) not in valid_songs_set:
                        continue
                    k = (r.singer, r.song)
                    st = state[k]
                    eps = ep_by_song.get(k, [])
                    active_eps = [(idx, er) for idx, er in eps if int(er["t_first"]) <= mn]
                    if active_eps:
                        _, curr_ep = active_eps[-1]
                        self_indices = [idx for idx, _ in eps]
                        t_first = int(curr_ep["t_first"])
                        t_elapsed = mn - t_first
                        feat_10d = [curr_ep[c] for c in feat_cols]
                        preds = asa.eval_unified_eb_knn_survival(
                            feat_10d, t0=t_elapsed, df_ep=df_ep, feat_cols=feat_cols,
                            scaler=scaler, knn=knn, h_global=h_global, n_global=n_global,
                            ep_lookup=ep_lookup, r_mean_self=float(r.relative_score),
                            exclude_indices=self_indices, k_neighbors=50, lam=0.03,
                            h_tail_floor=0.65, k_horizons=list(range(1, 13)), max_tau=34
                        )
                        p1, p3, p6 = round(preds[1]["s_cond"], 4), round(preds[3]["s_cond"], 4), round(preds[6]["s_cond"], 4)
                        exp_life = round(float(preds["lifespan"]), 2)
                        exp_future = float(preds["exp_future_rel"])
                        exp_tot_rel = round(st["acc"] + exp_future, 2)
                        exp_total_score = st["tot"] + exp_future * st["mult"]
                        sim_scores[k] = exp_total_score
                        surv_12m = [round(preds[kk]["s_cond"], 4) for kk in range(1, 13)]
                        acc_12m = []
                        run_sc = st["acc"]
                        for kk in range(1, 13):
                            run_sc += preds[kk]["s_cond"] * float(r.relative_score) * 0.65
                            acc_12m.append(round(run_sc, 2))
                        ci_val = round(float(curr_ep["ci_song"]), 4)
                        ep_m = int(curr_ep["episode_m"])
                        start_ym = m_ym_map.get(t_first, str(t_first))
                    else:
                        p1, p3, p6 = 0.0, 0.0, 0.0
                        exp_life, exp_tot_rel = float(st["app"]), round(st["acc"], 2)
                        surv_12m, acc_12m = [0.0] * 12, [round(st["acc"], 2)] * 12
                        ci_val = round(float(song_ci_map.get(k, 0.0)), 4)
                        ep_m, start_ym = 1, r.ym

                    pit_traj[(r.singer, r.song, int(mn))] = {"surv_12m": surv_12m, "acc_score_12m": acc_12m}
                    month_entries.append((k, {
                        "year": int(r.year), "month": int(r.month), "ym": r.ym, "month_number": int(mn),
                        "singer": r.singer, "song": r.song,
                        "historical_rank": rank_at_m[k],
                        "appearances_at_m": st["app"],
                        "original_score": round(float(r.original_score), 2) if pd.notna(r.original_score) else None,
                        "relative_score": round(float(r.relative_score), 2),
                        "accumulated_relative_score": round(st["acc"], 2),
                        "total_score": round(st["tot"], 2),
                        "virality": int(st["spread"]),
                        "ci_song": ci_val, "episode_m": ep_m, "start_ym": start_ym,
                        "p_surv_1m": p1, "p_surv_3m": p3, "p_surv_6m": p6,
                        "expected_lifespan": exp_life,
                        "expected_relative_score": exp_tot_rel,
                        "country": r.country, "language": r.language, "genre": r.genre, "group": r.group, "type": r.type,
                    }))

                # Simultaneous ranking across all songs (active songs use expected_total_score) -> unique ranks
                sim_ranked = sorted(sim_scores.items(), key=lambda kv: (kv[1], state[kv[0]]["acc"]), reverse=True)
                sim_rank_map = {kv[0]: i + 1 for i, kv in enumerate(sim_ranked)}
                for k_ent, rec in month_entries:
                    rec["expected_historical_rank"] = int(sim_rank_map[k_ent])
                    pit_rows.append(rec)

        self.pit_traj = pit_traj
        self.pit_song_details = pd.DataFrame(pit_rows).sort_values(["month_number", "historical_rank"], ascending=[False, True]).reset_index(drop=True)
        self.summary_total_detail = self.pit_song_details.copy()

    def _build_latest_month_trajectories(self):
        df_sub = self.df_songs_only[self.df_songs_only["month_number"] <= self.max_regular_month].copy()
        song_ci_map = dict(zip(zip(self.adv_song_ci["singer"], self.adv_song_ci["song"]), self.adv_song_ci["ci_song"]))
        df_ep, feat_cols = asa.segment_song_lifecycle_episodes(df_sub, song_ci_map, max_month=self.max_regular_month)
        ep_lookup = asa.build_episode_score_lookup(df_sub)
        h_global, _ = asa.compute_global_smoothed_hazard(df_ep, max_tau=self.max_regular_month)

        scaler = StandardScaler()
        X_ep = scaler.fit_transform(df_ep[feat_cols].values)
        knn = NearestNeighbors(n_neighbors=min(70, len(df_ep)), metric="euclidean").fit(X_ep)

        songs_latest = df_sub[df_sub["month_number"] == self.max_regular_month].sort_values("relative_score", ascending=False)[["singer", "song", "relative_score"]].drop_duplicates(subset=["singer", "song"])
        traj_records = []
        for _, r in songs_latest.iterrows():
            s_name, sg_name = r["singer"], r["song"]
            sub = df_ep[(df_ep["singer"] == s_name) & (df_ep["song"] == sg_name)]
            if sub.empty:
                continue
            curr_ep = sub.iloc[-1]
            t_first = int(curr_ep["t_first"])
            t0 = self.max_regular_month - t_first
            feat_10d = [curr_ep[c] for c in feat_cols]
            obs_rows = df_sub[(df_sub["singer"] == s_name) & (df_sub["song"] == sg_name) & (df_sub["month_number"] >= t_first)]
            r_mean_self = float(obs_rows["relative_score"].mean()) if not obs_rows.empty else 0.0
            r_obs_cum = float(df_sub[(df_sub["singer"] == s_name) & (df_sub["song"] == sg_name)]["relative_score"].sum())

            target_z = scaler.transform([feat_10d])[0]
            dists, indices = knn.kneighbors([target_z])
            mask = ~np.isin(indices[0], sub.index.tolist())
            dists, indices = dists[0][mask][:50], indices[0][mask][:50]
            w = 1.0 / (dists + 0.05)
            w /= np.sum(w)

            sub_nbrs = df_ep.iloc[indices]
            durations, deltas = sub_nbrs["duration_T"].values, sub_nbrs["delta"].values
            nbr_singers, nbr_songs, nbr_eps = sub_nbrs["singer"].values, sub_nbrs["song"].values, sub_nbrs["episode_m"].values

            s_hat = {0: 1.0}
            cum_s = 1.0
            for t_i in range(1, t0 + 13):
                n_wi = float(np.sum(w[durations >= t_i]))
                d_wi = float(np.sum(w[(durations == t_i) & (deltas == 1)]))
                h_t = (d_wi + 0.03 * h_global.get(t_i, 0.65)) / (n_wi + 0.03) if n_wi > 0 else max(0.65, h_global.get(t_i, 0.65))
                cum_s *= (1.0 - min(max(h_t, 0.0), 0.99))
                s_hat[t_i] = cum_s

            s_t0 = s_hat[t0]
            surv_12m, acc_score_12m = [], []
            running_exp_score = r_obs_cum
            for k in range(1, 13):
                p_surv = s_hat[t0 + k] / s_t0 if s_t0 > 0 else 0.0
                mask_act = durations >= (t0 + k + 1)
                w_act = float(np.sum(w[mask_act]))
                if w_act > 0:
                    exp_r = sum(w[ip] * ep_lookup.get((nbr_singers[ip], nbr_songs[ip], int(nbr_eps[ip]), t0 + k), 0.0) for ip, ia in enumerate(mask_act) if ia) / w_act
                else:
                    exp_r = r_mean_self * 0.80
                running_exp_score += p_surv * exp_r
                surv_12m.append(round(p_surv, 4))
                acc_score_12m.append(round(running_exp_score, 2))

            traj_records.append({
                "singer": s_name, "song": sg_name, "latest_month_rel": round(float(r["relative_score"]), 2),
                "country": obs_rows["country"].iloc[0], "language": obs_rows["language"].iloc[0],
                "genre": obs_rows["genre"].iloc[0], "group": obs_rows["group"].iloc[0],
                "surv_12m": surv_12m, "acc_score_12m": acc_score_12m
            })
        self.latest_trajectories = traj_records

    def apply_filters(self, df, filters):
        out = df
        if filters.get("month_start"):
            out = out[out["month_number"] >= int(filters["month_start"])]
        if filters.get("month_end"):
            out = out[out["month_number"] <= int(filters["month_end"])]
        for col in ["country", "language", "group", "genre", "singer", "song", "type"]:
            vals = _parse_multi(filters.get(col))
            if vals:
                if col == "singer":
                    duo_matches = {d for d, mems in self.duo_map.items() if any(m in vals for m in mems)}
                    out = out[out[col].isin(set(vals) | duo_matches)]
                else:
                    out = out[out[col].isin(vals)]
        return out

    def get_interconnected_options(self, filters):
        base = self.df_songs_only
        if filters.get("month_start"):
            base = base[base["month_number"] >= int(filters["month_start"])]
        if filters.get("month_end"):
            base = base[base["month_number"] <= int(filters["month_end"])]
        cols = ["country", "language", "group", "genre", "singer", "song", "type"]
        opts = {}
        for tc in cols:
            sub = base
            for oc in cols:
                if oc != tc:
                    vals = _parse_multi(filters.get(oc))
                    if vals:
                        if oc == "singer":
                            duo_matches = {d for d, mems in self.duo_map.items() if any(m in vals for m in mems)}
                            sub = sub[sub[oc].isin(set(vals) | duo_matches)]
                        else:
                            sub = sub[sub[oc].isin(vals)]
            if tc == "singer":
                s_set = set()
                for s_val in sub["singer"].dropna().unique():
                    if s_val in self.duo_map:
                        s_set.update(self.duo_map[s_val])
                    else:
                        s_set.add(s_val)
                opts[tc] = sorted(s_set)
            else:
                opts[tc] = sorted(sub[tc].dropna().unique().tolist())
        return opts

    def get_bootstrap_payload(self):
        m_df = self.df_songs[self.df_songs["is_formal"]][["month_number", "year", "month", "ym"]].drop_duplicates().sort_values("month_number")
        months = [{"month_number": int(r.month_number), "year": int(r.year), "month": int(r.month), "ym": r.ym} for r in m_df.itertuples()]
        m_ym_map = dict(zip(self.df_songs["month_number"], self.df_songs["ym"]))
        song_meta_map = self.df_songs_only.groupby(["singer", "song"])[["country", "language", "genre", "group"]].first().to_dict("index")
        hist_rank_lookup = dict(zip(zip(self.summary_songs["singer"], self.summary_songs["song"]), self.summary_songs["historical_rank"]))

        fc_rows = []
        for r in self.adv_forecast.to_dict("records"):
            r["current_historical_rank"] = hist_rank_lookup.get((r["singer"], r["song"]), 9999)
            r["start_ym"] = m_ym_map.get(r["episode_start_month"], str(r["episode_start_month"]))
            meta = song_meta_map.get((r["singer"], r["song"]), {})
            r["country"], r["language"], r["genre"], r["group"] = meta.get("country", ""), meta.get("language", ""), meta.get("genre", ""), meta.get("group", "")
            fc_rows.append(r)

        periods = [("2011/11-2015/8", 1, 39), ("2015/9-2020/8", 40, 99), ("2020/9-2023/5", 100, 132), ("2023/6-2026/9", 133, 172), ("2026/10-Current", 173, self.max_month)]
        exhibition_5p = {}
        for p_name, s_m, e_m in periods:
            sub = self.df_songs[(self.df_songs["month_number"] >= s_m) & (self.df_songs["month_number"] <= e_m)]
            sub_s = self.df_singers[(self.df_singers["month_number"] >= s_m) & (self.df_singers["month_number"] <= e_m)]
            exhibition_5p[p_name] = {
                "singers": self._compute_singer_metrics(sub_s).head(20).to_dict("records"),
                "songs": self._compute_song_metrics(sub).head(20).to_dict("records"),
                "types": self._compute_group_metrics(sub, "type").head(20).to_dict("records"),
                "countries": self._compute_group_metrics(sub, "country").head(20).to_dict("records"),
            }

        avg_rel_map = self.df_singers[self.df_singers["song"] != ""].groupby("singer")["relative_score"].mean().to_dict()
        meta_s_map = self.df_singers.groupby("singer")[["country", "language", "genre", "group"]].first().to_dict("index")
        quad_rows = []
        for r in self.quad_df.to_dict("records"):
            r["avg_relative_score"] = round(float(avg_rel_map.get(r["singer"], 0.0)), 2)
            ms = meta_s_map.get(r["singer"], {})
            r["country"], r["language"], r["genre"], r["group"] = ms.get("country", ""), ms.get("language", ""), ms.get("genre", ""), ms.get("group", "")
            quad_rows.append(r)

        col_en = {
            "編號": "ID", "歌手": "Singer", "歌曲": "Song", "國家": "Country", "語言": "Language",
            "獎懲": "Reward", "影響力": "Influence", "積分": "Points", "總分": "Total Score",
            "年": "Year", "年分": "Year", "年度": "Year", "月": "Month", "月份": "Month",
            "次數": "Times", "入選年分": "Inducted Year", "期限": "Term", "排名": "Rank", "名次": "Rank",
            "首次年": "First Year", "首次月": "First Month", "登場月數": "Active Months",
            "MVP入圍次數": "MVP Nominations", "MVP得獎次數": "MVP Wins",
            "符合高級條件1(得獎>0則入圍>=5,否則入圍>=7)": "Meets Tier-1 Rule",
            "名人堂歌曲數": "HOF Songs", "符合高級條件2(名下有名人堂歌曲)": "Meets Tier-2 Rule",
            "是否列入官方名人堂": "Official HOF", "獲獎": "Won", "獎項": "Award", "期別": "Period",
            "item": "Item", "year": "Year", "name": "Name", "award": "Award",
            "類型": "Type", "歌曲數": "Songs", "歌手數": "Singers",
            "分數": "Score", "前一年分數": "Previous Year Score",
        }
        val_en = [
            ("特殊貢獻(歌曲)", " Special Contribution (Song)"),
            ("特殊貢獻(歌手)", " Special Contribution (Singer)"),
            ("歌曲", "Song"),
            ("歌手", "Singer"),
            ("上半年", "H1"),
            ("下半年", "H2"),
        ]
        def _tr_awards(recs):
            out = []
            for row in recs:
                nr = {}
                for k, v in row.items():
                    nk = col_en.get(k, k)
                    if isinstance(v, str):
                        for zh, en in val_en:
                            if zh in v:
                                v = v.replace(zh, en)
                    nr[nk] = v
                out.append(nr)
            return out

        return {
            "data_source": self.data_source,
            "duo_map": self.duo_map,
            "months": months,
            "max_month": self.max_month,
            "max_regular_month": self.max_regular_month,
            "last_5y_start_month": months[max(0, len(months) - 60)]["month_number"] if months else 1,
            "filter_options": self.get_interconnected_options({}),
            "latest_forecast": fc_rows,
            "latest_trajectories": self.latest_trajectories,
            "quadrants": quad_rows,
            "awards": {
                "hof_singers": _tr_awards(self.hof_singers), "hof_songs": _tr_awards(self.hof_songs),
                "hof_candidates": _tr_awards(self.hof_candidates),
                "monthly_champions": _tr_awards(self.awards_monthly),
                "special_contribs": _tr_awards(self.awards_special_contrib),
                "annual_awards": _tr_awards(self.awards_annual),
                "nominees": _tr_awards(self.awards_nominees),
                "special_awards": _tr_awards(self.special_awards),
                "periods_5": exhibition_5p,
            },
            "summary": {
                "singers": self.summary_singers.to_dict("records"), "songs": self.summary_songs.to_dict("records"),
                "countries": self.summary_countries.to_dict("records"), "types": self.summary_types.to_dict("records"),
                "total_detail": self.summary_total_detail.to_dict("records"),
                "upper_full": self._compute_upper_rankings(self.max_regular_month, top_n=None, top_n_songs_year=None),
                "annual_competitiveness": self._compute_annual_competitiveness(self.df_songs_only),
            },
            "supplementary_meta": {
                "song_info_by_app_year": self.song_info_by_app_year,
                "song_info_by_rel_year": self.song_info_by_rel_year,
                "year_dist": self.year_dist,
            }
        }

    def _compute_annual_competitiveness(self, df_in):
        sub_all = df_in[(df_in["song"].astype(str).str.strip() != "") & (df_in["song"] != df_in["singer"])].copy()
        if sub_all.empty:
            return []
        rows = []
        for yr, ygrp in sub_all.groupby("year"):
            g = ygrp.groupby(["singer", "song"])["relative_score"].sum().reset_index().sort_values("relative_score", ascending=False).reset_index(drop=True)
            if g.empty:
                continue
            top10 = g.head(10)
            rows.append({
                "Year": int(yr),
                "Best Song": str(g.iloc[0]["song"]),
                "Singer": str(g.iloc[0]["singer"]),
                "Rank #1 Relative Score": round(float(g.iloc[0]["relative_score"]), 2),
                "Rank #10 Relative Score": round(float(g.iloc[9]["relative_score"]), 2) if len(g) >= 10 else "-",
                "Top 10 Avg Relative Score": round(float(top10["relative_score"].mean()), 3),
            })
        return sorted(rows, key=lambda r: r["Year"])

    def _compute_upper_rankings(self, target_month, top_n=5, top_n_songs_year=10, filters=None):
        reg_df = self.df_songs_only[self.df_songs_only["is_formal"]]
        reg_months = sorted(reg_df["month_number"].unique().tolist())
        default_m = reg_months[-1] if reg_months else self.max_month
        target_month = int(target_month) if target_month else default_m
        target_rows = reg_df[reg_df["month_number"] == target_month]
        if target_rows.empty:
            target_month = default_m
            target_rows = reg_df[reg_df["month_number"] == target_month]
        target_year = int(target_rows["year"].iloc[0])

        same_yr_reg = sorted(reg_df[(reg_df["year"] == target_year) & (reg_df["month_number"] < target_month)]["month_number"].unique().tolist())
        prev_m = same_yr_reg[-1] if same_yr_reg else None

        dim_f = {k: v for k, v in (filters or {}).items() if k in ("country", "language", "group", "genre", "singer", "song", "type") and v}
        src_songs = self.apply_filters(self.df_songs, dim_f) if dim_f else self.df_songs
        src_singers = self.apply_filters(self.df_singers, dim_f) if dim_f else self.df_singers
        src_reg = src_songs[(src_songs["song"] != "") & (src_songs["is_formal"])]

        m_df = src_reg[src_reg["month_number"] == target_month]
        y_df = src_songs[(src_songs["year"] == target_year) & (src_songs["month_number"] <= target_month)]
        y_df_s = src_singers[(src_singers["year"] == target_year) & (src_singers["month_number"] <= target_month)]
        py_df = src_songs[(src_songs["year"] == target_year) & (src_songs["month_number"] <= prev_m)] if prev_m else src_songs.iloc[0:0]
        py_df_s = src_singers[(src_singers["year"] == target_year) & (src_singers["month_number"] <= prev_m)] if prev_m else src_singers.iloc[0:0]

        def rank_diff(curr_list, prev_ranks, key_fn):
            out = []
            for idx, r in enumerate(curr_list, 1):
                pr = prev_ranks.get(key_fn(r))
                r["rank"] = idx
                r["rank_change"] = "NEW" if pr is None else (f"▲{pr - idx}" if pr > idx else (f"▼{idx - pr}" if pr < idx else "-"))
                out.append(r)
            return out

        cum_app_map = reg_df[reg_df["month_number"] <= target_month].groupby(["singer", "song"]).size().to_dict()
        m_sorted = m_df.sort_values("relative_score", ascending=False)
        if top_n:
            m_sorted = m_sorted.head(top_n)
        upper_top5_songs = [{"rank": i + 1, "singer": r.singer, "song": r.song, "appearance_times": int(cum_app_map.get((r.singer, r.song), 1)), "relative_score": round(float(r.relative_score), 2)} for i, r in enumerate(m_sorted.itertuples())]

        singer_first = self.df_singers.sort_values(["year", "month"]).groupby("singer").first()[["year", "month"]].to_dict("index")
        def singer_ytd(d_s):
            if d_s.empty:
                return pd.DataFrame(columns=["singer", "times", "reward", "influence", "points", "first_year", "first_month"])
            sm = self._compute_singer_metrics(d_s).rename(columns={"appearances": "times"})
            sm["first_year"] = sm["singer"].map(lambda s: int(singer_first.get(s, {"year": target_year})["year"]))
            sm["first_month"] = sm["singer"].map(lambda s: float(singer_first.get(s, {"month": 1})["month"]))
            return sm.sort_values(["reward", "times", "points", "first_year", "first_month"], ascending=[False, False, False, False, False]).reset_index(drop=True)

        curr_s, prev_s = singer_ytd(y_df_s), singer_ytd(py_df_s)
        cs_out = curr_s.head(top_n) if top_n else curr_s
        upper_top5_singers = rank_diff(cs_out[["singer", "times", "reward", "influence", "points"]].to_dict("records"), {r.singer: i + 1 for i, r in enumerate(prev_s.itertuples())}, lambda r: r["singer"])

        rookies = curr_s[curr_s["first_year"] == target_year] if target_year != 2011 else curr_s.iloc[0:0]
        prev_r = prev_s[prev_s["first_year"] == target_year] if target_year != 2011 else prev_s.iloc[0:0]
        rk_out = rookies.head(top_n) if top_n else rookies
        upper_top5_rookies = rank_diff(rk_out[["singer", "times", "reward", "influence", "points"]].to_dict("records"), {r.singer: i + 1 for i, r in enumerate(prev_r.itertuples())}, lambda r: r["singer"])

        prior_hist = self.df_singers[self.df_singers["year"] < target_year]
        prev_act_rew = {s_name: float(prior_hist[(prior_hist["singer"] == s_name) & (prior_hist["year"] == ly)]["reward"].sum()) for s_name, ly in prior_hist.groupby("singer")["year"].max().items()} if not prior_hist.empty else {}

        def build_imp(df_c):
            if target_year == 2011 or df_c.empty:
                return df_c.iloc[0:0]
            sub = df_c[df_c["first_year"] < target_year].copy()
            sub["step_improve"] = sub.apply(lambda r: round(r["reward"] - prev_act_rew.get(r["singer"], 0.0), 2), axis=1)
            return sub[sub["step_improve"] > 0].sort_values(["step_improve", "points"], ascending=[False, False]).reset_index(drop=True)

        curr_imp, prev_imp = build_imp(curr_s), build_imp(prev_s)
        imp_out = curr_imp.head(top_n) if top_n else curr_imp
        imp_recs = imp_out[["singer", "times", "reward", "step_improve", "influence", "points"]].rename(columns={"step_improve": "reward_improve"}).to_dict("records")
        upper_top5_improved = rank_diff(imp_recs, {r.singer: i + 1 for i, r in enumerate(prev_imp.itertuples())}, lambda r: r["singer"])

        curr_t, prev_t = self._compute_group_metrics(y_df, "type"), self._compute_group_metrics(py_df, "type")
        ct_out = curr_t.head(top_n) if top_n else curr_t
        upper_top5_types = rank_diff(ct_out.to_dict("records"), {getattr(r, "type"): i + 1 for i, r in enumerate(prev_t.itertuples())}, lambda r: r["type"])

        curr_c, prev_c = self._compute_group_metrics(y_df, "country"), self._compute_group_metrics(py_df, "country")
        cc_out = curr_c.head(top_n) if top_n else curr_c
        upper_top5_countries = rank_diff(cc_out.to_dict("records"), {getattr(r, "country"): i + 1 for i, r in enumerate(prev_c.itertuples())}, lambda r: r["country"])

        curr_sg = y_df[y_df["song"] != ""].groupby(["singer", "song"]).agg(appearance_times=("month_number", "count"), relative_score=("relative_score", "sum")).reset_index().sort_values("relative_score", ascending=False)
        prev_sg = py_df[py_df["song"] != ""].groupby(["singer", "song"]).agg(relative_score=("relative_score", "sum")).reset_index().sort_values("relative_score", ascending=False)
        csg_out = curr_sg.head(top_n_songs_year) if top_n_songs_year else curr_sg
        upper_top10_songs = rank_diff(csg_out.round(2).to_dict("records"), {(r.singer, r.song): i + 1 for i, r in enumerate(prev_sg.itertuples())}, lambda r: (r["singer"], r["song"]))

        return {
            "target_month": target_month, "top5_songs_month": upper_top5_songs,
            "top5_singers_year": upper_top5_singers, "top5_rookies_year": upper_top5_rookies,
            "top5_improved_year": upper_top5_improved, "top5_types_year": upper_top5_types,
            "top5_countries_year": upper_top5_countries, "top10_songs_year": upper_top10_songs,
        }

    def get_song_summary(self, filters):
        m_start = int(filters["month_start"]) if filters.get("month_start") else 1
        m_end = int(filters["month_end"]) if filters.get("month_end") else self.max_regular_month
        df_f = self.apply_filters(self.df_songs_only, filters)
        df_sf = self.apply_filters(self.df_singers, filters)

        s_m = self._compute_singer_metrics(df_sf)
        sg_m = self._compute_song_metrics(df_f)
        c_m = self._compute_group_metrics(df_f, "country")
        t_m = self._compute_group_metrics(df_f, "type")

        # Enrich singers with ALL summary_singers columns
        if not df_sf.empty and not s_m.empty:
            s_m = s_m.rename(columns={"appearances": "nominate_times"})
            s_m.insert(0, "period_rank", range(1, len(s_m) + 1))
            s_songs = df_sf[df_sf["song"] != ""]
            s_formal = s_songs[s_songs["original_score"].fillna(0) > 0]
            s_meta_agg = s_formal.groupby("singer").agg(
                avg_singer=("singer_score", "mean"), avg_lyrics=("lyrics", "mean"),
                avg_melody=("melody", "mean"), avg_memory=("memory", "mean"),
                avg_feeling=("feeling", "mean"), avg_original=("original_score", "mean"),
                country=("country", "first"), language=("language", "first"),
                genre=("genre", "first"), group=("group", "first"), type=("type", "first"),
            ).reset_index()
            s_all_agg = s_songs.groupby("singer").agg(
                num_songs=("song", "nunique"), total_appearance=("song", "count"),
                avg_relative=("relative_score", "mean"),
            ).reset_index()
            s_acc = df_sf.groupby("singer").agg(
                accumulated_relative_score=("relative_score", "sum"),
                appear_months=("month_number", "nunique"),
                first_m=("month_number", "min"), last_m=("month_number", "max"),
            ).reset_index()
            ym_map = dict(zip(self.df_songs["month_number"], self.df_songs["ym"]))
            s_acc["first_appearance"] = s_acc["first_m"].map(lambda m: ym_map.get(m, str(m)))
            s_acc["latest_appearance"] = s_acc["last_m"].map(lambda m: ym_map.get(m, str(m)))
            s_static = self.summary_singers[["singer", "historical_rank", "nearest_singer", "ci", "kmeans_type", "knn_peer_type", "num_top100_songs"]]
            s_m = (
                s_m.merge(s_all_agg, on="singer", how="left")
                .merge(s_meta_agg, on="singer", how="left")
                .merge(s_acc.drop(columns=["first_m", "last_m"]), on="singer", how="left")
                .merge(s_static, on="singer", how="left")
            )
            s_m = s_m[s_m["avg_original"].fillna(0) > 0].fillna(0).round(2)

        # Enrich songs with ALL summary_songs columns
        if not df_f.empty and not sg_m.empty:
            df_formal_f = df_f[(df_f["original_score"].fillna(0) > 0) & (df_f["song"] != df_f["singer"])]
            avgs = df_formal_f.groupby(["singer", "song"]).agg(
                avg_singer=("singer_score", "mean"), avg_lyrics=("lyrics", "mean"),
                avg_melody=("melody", "mean"), avg_memory=("memory", "mean"),
                avg_feeling=("feeling", "mean"), avg_original=("original_score", "mean"),
                country=("country", "first"), language=("language", "first"),
                genre=("genre", "first"), group=("group", "first"), type=("type", "first"),
            ).reset_index()
            sg_all = df_f.groupby(["singer", "song"]).agg(
                avg_relative=("relative_score", "mean"),
                first_m=("month_number", "min"), last_m=("month_number", "max"),
            ).reset_index()
            ym_map = dict(zip(self.df_songs["month_number"], self.df_songs["ym"]))
            sg_all["first_appearance"] = sg_all["first_m"].map(lambda m: ym_map.get(m, str(m)))
            sg_all["latest_appearance"] = sg_all["last_m"].map(lambda m: ym_map.get(m, str(m)))
            sg_m = sg_m.rename(columns={"appearances": "total_appearance", "accumulated_rel": "accumulated_relative_score"})
            sg_m = sg_m.merge(avgs, on=["singer", "song"], how="left").merge(sg_all.drop(columns=["first_m", "last_m"]), on=["singer", "song"], how="left")
            sg_m = sg_m[(sg_m["song"] != sg_m["singer"]) & (sg_m["avg_original"].fillna(0) > 0)].reset_index(drop=True)
            sg_m.insert(0, "period_rank", range(1, len(sg_m) + 1))

            pit_end = self.pit_song_details[self.pit_song_details["month_number"] <= m_end].sort_values("month_number").groupby(["singer", "song"]).last().reset_index()
            pit_cols = ["singer", "song", "historical_rank", "ci_song", "p_surv_1m", "p_surv_3m", "p_surv_6m", "expected_lifespan", "expected_relative_score", "expected_historical_rank"]
            sg_static = self.summary_songs[["singer", "song", "p_appear_1m", "p_appear_12m", "retrieval_times", "is_top100"]]
            sg_m = sg_m.merge(pit_end[pit_cols].rename(columns={"ci_song": "ci"}), on=["singer", "song"], how="left").merge(sg_static, on=["singer", "song"], how="left").fillna(0).round(4)

        # Enrich countries & types with ALL summary_countries / summary_types columns
        ym_map = dict(zip(self.df_songs["month_number"], self.df_songs["ym"]))
        def _enrich_grp(gm, col, static_df):
            if gm.empty or df_f.empty:
                return gm
            gm = gm.rename(columns={"reward": "accumulated_rewards"})
            gm.insert(0, "period_rank", range(1, len(gm) + 1))
            g_dates = df_f.groupby(col).agg(first_m=("month_number", "min"), last_m=("month_number", "max")).reset_index()
            g_dates["first_appearance"] = g_dates["first_m"].map(lambda m: ym_map.get(m, str(m)))
            g_dates["latest_appearance"] = g_dates["last_m"].map(lambda m: ym_map.get(m, str(m)))
            return gm.merge(g_dates[[col, "first_appearance", "latest_appearance"]], on=col, how="left").merge(static_df[[col, "historical_rank", "num_top100_songs"]], on=col, how="left").fillna(0)

        c_m = _enrich_grp(c_m, "country", self.summary_countries)
        t_m = _enrich_grp(t_m, "type", self.summary_types)

        pit_f = self.apply_filters(self.pit_song_details, filters) if not self.pit_song_details.empty else self.pit_song_details
        return {
            "singers": s_m.to_dict("records"),
            "songs": sg_m.to_dict("records"),
            "countries": c_m.to_dict("records"),
            "types": t_m.to_dict("records"),
            "total_detail": pit_f.to_dict("records"),
            "annual_competitiveness": self._compute_annual_competitiveness(df_f),
        }

    def get_song_summary_lower(self, target_month):
        tm = int(target_month) if target_month else self.max_regular_month
        return {
            "upper_full": self._compute_upper_rankings(tm, top_n=None, top_n_songs_year=None),
            "annual_competitiveness": self._compute_annual_competitiveness(self.df_songs_only[self.df_songs_only["month_number"] <= tm]),
        }

    def get_main_dashboard(self, target_month, filters):
        reg_df = self.df_songs_only[self.df_songs_only["is_formal"]]
        reg_months = sorted(reg_df["month_number"].unique().tolist())
        default_m = reg_months[-1] if reg_months else self.max_month
        target_month = int(target_month) if target_month else default_m
        target_rows = reg_df[reg_df["month_number"] == target_month]
        if target_rows.empty:
            target_month = default_m
            target_rows = reg_df[reg_df["month_number"] == target_month]
        target_year = int(target_rows["year"].iloc[0])

        same_yr_reg = sorted(reg_df[(reg_df["year"] == target_year) & (reg_df["month_number"] < target_month)]["month_number"].unique().tolist())
        prev_m = same_yr_reg[-1] if same_yr_reg else None

        m_df = reg_df[reg_df["month_number"] == target_month]
        y_df = self.df_songs[(self.df_songs["year"] == target_year) & (self.df_songs["month_number"] <= target_month)]
        y_df_s = self.df_singers[(self.df_singers["year"] == target_year) & (self.df_singers["month_number"] <= target_month)]
        py_df = self.df_songs[(self.df_songs["year"] == target_year) & (self.df_songs["month_number"] <= prev_m)] if prev_m else self.df_songs.iloc[0:0]
        py_df_s = self.df_singers[(self.df_singers["year"] == target_year) & (self.df_singers["month_number"] <= prev_m)] if prev_m else self.df_singers.iloc[0:0]

        def rank_diff(curr_list, prev_ranks, key_fn):
            out = []
            for idx, r in enumerate(curr_list, 1):
                pr = prev_ranks.get(key_fn(r))
                r["rank"] = idx
                r["rank_change"] = "NEW" if pr is None else (f"▲{pr - idx}" if pr > idx else (f"▼{idx - pr}" if pr < idx else "-"))
                out.append(r)
            return out

        cum_app_map = reg_df[reg_df["month_number"] <= target_month].groupby(["singer", "song"]).size().to_dict()
        upper_top5_songs = [{"rank": i + 1, "singer": r.singer, "song": r.song, "appearance_times": int(cum_app_map.get((r.singer, r.song), 1)), "relative_score": round(float(r.relative_score), 2)} for i, r in enumerate(m_df.sort_values("relative_score", ascending=False).head(5).itertuples())]

        singer_first = self.df_singers.sort_values(["year", "month"]).groupby("singer").first()[["year", "month"]].to_dict("index")
        def singer_ytd(d_s):
            if d_s.empty:
                return pd.DataFrame(columns=["singer", "times", "reward", "influence", "points", "first_year", "first_month"])
            sm = self._compute_singer_metrics(d_s).rename(columns={"appearances": "times"})
            sm["first_year"] = sm["singer"].map(lambda s: int(singer_first.get(s, {"year": target_year})["year"]))
            sm["first_month"] = sm["singer"].map(lambda s: float(singer_first.get(s, {"month": 1})["month"]))
            return sm.sort_values(["reward", "times", "points", "first_year", "first_month"], ascending=[False, False, False, False, False]).reset_index(drop=True)

        curr_s, prev_s = singer_ytd(y_df_s), singer_ytd(py_df_s)
        upper_top5_singers = rank_diff(curr_s.head(5)[["singer", "times", "reward", "influence", "points"]].to_dict("records"), {r.singer: i + 1 for i, r in enumerate(prev_s.itertuples())}, lambda r: r["singer"])

        rookies = curr_s[curr_s["first_year"] == target_year] if target_year != 2011 else curr_s.iloc[0:0]
        prev_r = prev_s[prev_s["first_year"] == target_year] if target_year != 2011 else prev_s.iloc[0:0]
        upper_top5_rookies = rank_diff(rookies.head(5)[["singer", "times", "reward", "influence", "points"]].to_dict("records"), {r.singer: i + 1 for i, r in enumerate(prev_r.itertuples())}, lambda r: r["singer"])

        prior_hist = self.df_singers[self.df_singers["year"] < target_year]
        prev_act_rew = {s_name: float(prior_hist[(prior_hist["singer"] == s_name) & (prior_hist["year"] == ly)]["reward"].sum()) for s_name, ly in prior_hist.groupby("singer")["year"].max().items()} if not prior_hist.empty else {}

        def build_imp(df_c):
            if target_year == 2011 or df_c.empty:
                return df_c.iloc[0:0]
            sub = df_c[df_c["first_year"] < target_year].copy()
            sub["step_improve"] = sub.apply(lambda r: round(r["reward"] - prev_act_rew.get(r["singer"], 0.0), 2), axis=1)
            return sub[sub["step_improve"] > 0].sort_values(["step_improve", "points"], ascending=[False, False]).reset_index(drop=True)

        curr_imp, prev_imp = build_imp(curr_s), build_imp(prev_s)
        upper_top5_improved = rank_diff(curr_imp.head(5)[["singer", "times", "reward", "step_improve", "influence", "points"]].rename(columns={"step_improve": "reward_improve"}).to_dict("records"), {r.singer: i + 1 for i, r in enumerate(prev_imp.itertuples())}, lambda r: r["singer"])

        curr_t, prev_t = self._compute_group_metrics(y_df, "type"), self._compute_group_metrics(py_df, "type")
        upper_top5_types = rank_diff(curr_t.head(5).to_dict("records"), {getattr(r, "type"): i + 1 for i, r in enumerate(prev_t.itertuples())}, lambda r: r["type"])

        curr_c, prev_c = self._compute_group_metrics(y_df, "country"), self._compute_group_metrics(py_df, "country")
        upper_top5_countries = rank_diff(curr_c.head(5).to_dict("records"), {getattr(r, "country"): i + 1 for i, r in enumerate(prev_c.itertuples())}, lambda r: r["country"])

        curr_sg = y_df[y_df["song"] != ""].groupby(["singer", "song"]).agg(appearance_times=("month_number", "count"), relative_score=("relative_score", "sum")).reset_index().sort_values("relative_score", ascending=False)
        prev_sg = py_df[py_df["song"] != ""].groupby(["singer", "song"]).agg(relative_score=("relative_score", "sum")).reset_index().sort_values("relative_score", ascending=False)
        upper_top10_songs = rank_diff(curr_sg.head(10).round(2).to_dict("records"), {(r.singer, r.song): i + 1 for i, r in enumerate(prev_sg.itertuples())}, lambda r: (r["singer"], r["song"]))

        f_curr = dict(filters)
        m_end_val = min(int(f_curr["month_end"]) if f_curr.get("month_end") else target_month, target_month)
        f_curr["month_end"] = m_end_val
        prev_reg_lower = [m for m in reg_months if m < m_end_val]
        prev_end_val = prev_reg_lower[-1] if prev_reg_lower else None
        f_prev = dict(f_curr)
        if prev_end_val:
            f_prev["month_end"] = prev_end_val

        has_dim_filters = any(_parse_multi(f_curr.get(c)) for c in ["country", "language", "group", "genre", "singer", "song"])
        is_default_latest = (not has_dim_filters) and (not f_curr.get("month_start") or int(f_curr["month_start"]) <= 1) and (m_end_val == self.max_regular_month)

        df_fc, df_sfc = self.apply_filters(self.df_songs, f_curr), self.apply_filters(self.df_singers, f_curr)
        df_fp = self.apply_filters(self.df_songs, f_prev) if prev_end_val else self.df_songs.iloc[0:0]
        df_sfp = self.apply_filters(self.df_singers, f_prev) if prev_end_val else self.df_singers.iloc[0:0]

        export_full = str(filters.get("export_full", "")).lower() in ("1", "true", "yes")
        lower_5p = {}
        for p_label, s_m in [("Historical", 1), ("After 2015/9", 40), ("After 2020/9", 100), ("After 2023/6", 133), ("After 2026/10", 173)]:
            sub_c, sub_sc = df_fc[df_fc["month_number"] >= s_m], df_sfc[df_sfc["month_number"] >= s_m]
            sub_p, sub_sp = df_fp[df_fp["month_number"] >= s_m], df_sfp[df_sfp["month_number"] >= s_m]
            sg_c, sg_p = self._compute_song_metrics(sub_c), self._compute_song_metrics(sub_p)
            s_c, s_p = self._compute_singer_metrics(sub_sc), self._compute_singer_metrics(sub_sp)
            t_c, t_p = self._compute_group_metrics(sub_c, "type"), self._compute_group_metrics(sub_p, "type")
            c_c, c_p = self._compute_group_metrics(sub_c, "country"), self._compute_group_metrics(sub_p, "country")
            pre = self._get_sql_5p_block(p_label) if (is_default_latest and not export_full) else None

            def enrich_vs_prev(df_now, df_old, key_fn, val_col, pre_list=None):
                old_map = {key_fn(r): (i + 1, getattr(r, val_col)) for i, r in enumerate(df_old.itertuples())}
                base_list = pre_list if pre_list else df_now.to_dict("records")
                recs = []
                for idx, row in enumerate(base_list, 1):
                    k = key_fn(type("O", (), row))
                    pr, pv = old_map.get(k, (None, None))
                    row["rank"] = idx
                    row["rank_change"] = "NEW" if pr is None else (f"▲{pr - idx}" if pr > idx else (f"▼{idx - pr}" if pr < idx else "-"))
                    row["score_changed"] = bool(prev_end_val is not None and ((pv is None and float(row.get(val_col, 0)) > 0) or (pv is not None and round(float(row.get(val_col, 0)), 2) != round(float(pv), 2))))
                    recs.append(row)
                return recs

            lower_5p[p_label] = {
                "songs": enrich_vs_prev(sg_c if export_full else sg_c.head(20), sg_p, lambda r: (r.singer, r.song), "total_score", pre["songs"] if pre else None),
                "singers": enrich_vs_prev(s_c if export_full else s_c.head(20), s_p, lambda r: r.singer, "points", pre["singers"] if pre else None),
                "types": enrich_vs_prev(t_c if export_full else t_c.head(10), t_p, lambda r: r.type, "influence", pre["types"] if pre else None),
                "countries": enrich_vs_prev(c_c if export_full else c_c.head(10), c_p, lambda r: r.country, "influence", pre["countries"] if pre else None),
            }

        return {
            "upper": {
                "target_month": target_month, "top5_songs_month": upper_top5_songs,
                "top5_singers_year": upper_top5_singers, "top5_rookies_year": upper_top5_rookies,
                "top5_improved_year": upper_top5_improved, "top5_types_year": upper_top5_types,
                "top5_countries_year": upper_top5_countries, "top10_songs_year": upper_top10_songs,
            },
            "lower_5p": lower_5p,
            "options": self.get_interconnected_options(f_curr),
        }

    def get_historical_trends(self, filters):
        df_f = self.apply_filters(self.df_songs_only, filters)
        df_sf = self.apply_filters(self.df_singers, filters)

        kpis = {
            "total_songs": int(df_f[["singer", "song"]].drop_duplicates().shape[0]),
            "total_singers": int(df_sf["singer"].nunique()),
            "total_countries": int(df_f["country"].nunique()),
            "total_types": int(df_f["type"].nunique()),
        }

        export_full = str(filters.get("export_full", "")).lower() in ("1", "true", "yes")
        u_songs = df_f[["singer", "song", "language", "genre", "country"]].drop_duplicates()
        def top5_others(series):
            vc = series.value_counts()
            if export_full or len(vc) <= 5:
                return vc.to_dict()
            d = vc.head(5).to_dict()
            d["Others"] = int(vc.iloc[5:].sum())
            return d

        pies = {"language": top5_others(u_songs["language"]), "genre": top5_others(u_songs["genre"]), "country": top5_others(u_songs["country"])}

        df_no_lbl = df_f[df_f["label"].fillna("").astype(str).str.strip() == ""]
        top20_rel = df_no_lbl.sort_values("relative_score_4d", ascending=False)
        if not export_full:
            top20_rel = top20_rel.head(20)
        bar_rel = [{
            "label": _wrap_label(f"{r.singer} - {r.song} ({r.ym})"),
            "value": round(float(r.relative_score_4d), 4),
            "text": f"{float(r.relative_score_4d):.4f}"
        } for r in top20_rel.itertuples()]

        df_feel = df_f.copy()
        df_feel["first_m"] = df_feel.apply(lambda r: self.song_first_m.get((r["singer"], r["song"]), r["month_number"]), axis=1)
        top20_feel = df_feel.sort_values(["feeling", "relative_score", "acc_rel_excel", "first_m"], ascending=[False, False, True, False])
        if not export_full:
            top20_feel = top20_feel.head(20)
        bar_feel = [{
            "label": _wrap_label(f"{r.singer} - {r.song} ({r.ym})"),
            "value": round(float(r.feeling), 2),
            "hover": f"Feeling: {r.feeling:.1f} | Relative Score: {r.relative_score:.2f}"
        } for r in top20_feel.itertuples()]

        hist_rank_map = dict(zip(zip(self.summary_songs["singer"], self.summary_songs["song"]), self.summary_songs["historical_rank"]))
        song_m = self._compute_song_metrics(df_f)
        top20_vir = song_m.sort_values(["virality", "accumulated_rel"], ascending=[False, False])
        if not export_full:
            top20_vir = top20_vir.head(20)
        bar_vir = [{
            "label": _wrap_label(f"{r.singer} - {r.song}"),
            "value": int(r.virality),
            "hover": f"Virality: {int(r.virality)} | Historical Rank: #{hist_rank_map.get((r.singer, r.song), '-')}"
        } for r in top20_vir.itertuples()]

        m_end = int(filters["month_end"]) if filters.get("month_end") else self.max_regular_month
        m_start = int(filters["month_start"]) if filters.get("month_start") else max(1, m_end - 59)
        reg_axis = self.df_songs[(self.df_songs["is_formal"]) & (self.df_songs["month_number"] >= m_start) & (self.df_songs["month_number"] <= m_end)][["month_number", "ym"]].drop_duplicates().sort_values("month_number")
        all_m_nums, all_yms = reg_axis["month_number"].tolist(), reg_axis["ym"].tolist()

        f_no_start = dict(filters)
        f_no_start.pop("month_start", None)
        f_no_start["month_end"] = m_end
        df_hist = self.apply_filters(self.df_songs, f_no_start)
        df_hist_s = self.apply_filters(self.df_singers, f_no_start)

        def build_10_lines(d_full, kind, top_n=10):
            if d_full.empty or not all_m_nums:
                return {"x": all_yms, "series": []}
            if kind == "song":
                top_df = self._compute_song_metrics(d_full)
                if top_n:
                    top_df = top_df.head(top_n)
                series = []
                for r in top_df.itertuples():
                    sub = d_full[(d_full["singer"] == r.singer) & (d_full["song"] == r.song)]
                    vals = [self._compute_song_metrics(sub[sub["month_number"] <= m])["total_score"].sum() for m in all_m_nums]
                    series.append({"name": f"{r.singer} - {r.song}", "y": [round(float(v), 2) for v in vals]})
                return {"x": all_yms, "series": series}
            elif kind == "singer":
                top_df = self._compute_singer_metrics(d_full)
                if top_n:
                    top_df = top_df.head(top_n)
                series = []
                for r in top_df.itertuples():
                    sub = d_full[d_full["singer"] == r.singer]
                    vals = [self._compute_singer_metrics(sub[sub["month_number"] <= m])["influence"].sum() for m in all_m_nums]
                    series.append({"name": r.singer, "y": [round(float(v), 2) for v in vals]})
                return {"x": all_yms, "series": series}
            else:
                col = kind
                gm_top = self._compute_group_metrics(d_full, col)
                top_names = (gm_top.head(top_n) if top_n else gm_top)[col].tolist()
                inf_by_m = {n: [] for n in top_names}
                for m in all_m_nums:
                    gm = self._compute_group_metrics(d_full[d_full["month_number"] <= m], col)
                    gm_map = dict(zip(gm[col], gm["influence"]))
                    for n in top_names:
                        inf_by_m[n].append(round(float(gm_map.get(n, 0.0)), 2))
                return {"x": all_yms, "series": [{"name": n, "y": inf_by_m[n]} for n in top_names]}

        n_lim = None if export_full else 10
        return {
            "kpis": kpis, "pies": pies,
            "bars": {"rel": bar_rel, "feeling": bar_feel, "virality": bar_vir},
            "lines": {
                "songs_total": build_10_lines(df_hist, "song", n_lim),
                "singers_inf": build_10_lines(df_hist_s, "singer", n_lim),
                "countries_inf": build_10_lines(df_hist, "country", n_lim),
                "types_inf": build_10_lines(df_hist, "type", n_lim),
            },
            "options": self.get_interconnected_options(filters),
        }

    def get_advanced_stats(self, filters):
        df_f = self.apply_filters(self.df_songs_only, filters)
        df_sf = self.apply_filters(self.df_singers, filters)

        df_gs_in = df_f[df_f["label"].fillna("").astype(str).str.strip() == ""].copy()
        gs_df = asa.compute_genius_shock_detection(df_gs_in, window=12) if not df_gs_in.empty else pd.DataFrame()
        if not gs_df.empty:
            gs_df = gs_df[gs_df["year"] >= 2012]
        shock_explanations = []
        if not gs_df.empty:
            for s in gs_df[gs_df["is_genius_shock"]].itertuples():
                m_num = int(s.month_number)
                m_songs = df_gs_in[df_gs_in["month_number"] == m_num].sort_values("relative_score", ascending=False)
                top3 = [f"{r.singer} - {r.song} ({r.relative_score:.2f})" for r in m_songs.head(3).itertuples()]
                desc = (f"Positive Shock: {', '.join(top3)} lifted avg to {s.avg_relative_score:.2f}" if "Positive" in str(s.shock_type)
                        else f"Negative Shock: Lacked outliers (max {top3[0] if top3 else 'N/A'}), avg {s.avg_relative_score:.2f}")
                shock_explanations.append({"Month": f"{int(s.year)}/{int(s.month):02d}", "Z_shock": round(float(s.z_shock), 2), "p_value": round(float(s.p_value), 4), "Type": str(s.shock_type), "Explanation": desc})

        export_full = str(filters.get("export_full", "")).lower() in ("1", "true", "yes")
        ci_tables = {"top20_ci_singers": [], "top20_hist_singers": [], "top20_ci_songs": [], "top20_hist_songs": [],
                     "top10_ci_countries": [], "top10_hist_countries": [], "top10_ci_types": [], "top10_hist_types": []}
        has_filters = any(_parse_multi(filters.get(c)) for c in ["country", "language", "group", "genre", "singer", "song"])
        if not df_f.empty:
            sci = asa.compute_song_ci_diagnostics(df_f)
            s_ci = asa.compute_singer_ci_diagnostics(df_sf)
            s_ci_map = dict(zip(s_ci["singer"], s_ci["ci_singer"]))
            sg_ci_map = dict(zip(zip(sci["singer"], sci["song"]), sci["ci_song"]))

            ci_tables["top20_ci_singers"] = (s_ci if export_full else s_ci.head(20))[["singer", "unique_songs", "mu_singer", "ci_singer"]].to_dict("records")
            ci_tables["top20_ci_songs"] = (sci if export_full else sci.head(20))[["singer", "song", "appearances", "mu_song", "ci_song"]].to_dict("records")
            if not has_filters:
                ci_tables["top20_hist_singers"] = (self.summary_singers if export_full else self.summary_singers.head(20))[["historical_rank", "singer", "influence", "ci"]].to_dict("records")
                ci_tables["top20_hist_songs"] = (self.summary_songs if export_full else self.summary_songs.head(20))[["historical_rank", "singer", "song", "total_score", "ci"]].to_dict("records")
            else:
                hist_s = self._compute_singer_metrics(df_sf)
                if not export_full:
                    hist_s = hist_s.head(20)
                hist_s["ci"] = hist_s["singer"].map(s_ci_map)
                ci_tables["top20_hist_singers"] = hist_s[["singer", "influence", "points", "ci"]].to_dict("records")
                hist_sg = self._compute_song_metrics(df_f)
                if not export_full:
                    hist_sg = hist_sg.head(20)
                hist_sg["ci"] = [sg_ci_map.get((r.singer, r.song), 0.0) for r in hist_sg.itertuples()]
                ci_tables["top20_hist_songs"] = hist_sg[["singer", "song", "total_score", "accumulated_rel", "ci"]].to_dict("records")

            valid = df_f.dropna(subset=["singer_score", "lyrics", "melody", "memory", "feeling"])
            for grp_col, k_ci, k_hist in [("country", "top10_ci_countries", "top10_hist_countries"), ("type", "top10_ci_types", "top10_hist_types")]:
                s_lvl = valid.groupby([grp_col, "singer", "song"])[["singer_score", "lyrics", "melody", "memory", "feeling"]].mean().reset_index()
                g_recs = []
                for gn, grp in s_lvl.groupby(grp_col):
                    xb = np.array([grp["singer_score"].mean(), grp["lyrics"].mean(), grp["melody"].mean(), grp["memory"].mean(), grp["feeling"].mean()])
                    mu = float(np.dot(xb, asa.WEIGHTS))
                    var = float(np.dot((xb - mu) ** 2, asa.WEIGHTS) / asa.DENOM_UNBIASED)
                    ci = 1.0 - (math.sqrt(max(var, 0.0)) / mu if mu > 0 else 0.0)
                    g_recs.append({grp_col: gn, "unique_songs": len(grp), "mu": round(mu, 2), "ci": round(ci, 4)})
                df_gci = pd.DataFrame(g_recs).sort_values("ci", ascending=False)
                ci_tables[k_ci] = (df_gci if export_full else df_gci.head(10)).to_dict("records")
                ci_map = dict(zip(df_gci[grp_col], df_gci["ci"]))
                if not has_filters:
                    src = self.summary_countries if grp_col == "country" else self.summary_types
                    h10 = (src if export_full else src.head(10))[[grp_col, "historical_rank", "influence"]].copy()
                    h10["ci"] = h10[grp_col].map(ci_map)
                    ci_tables[k_hist] = h10.to_dict("records")
                else:
                    h_gm = self._compute_group_metrics(df_f, grp_col)
                    if not export_full:
                        h_gm = h_gm.head(10)
                    h_gm["ci"] = h_gm[grp_col].map(ci_map)
                    ci_tables[k_hist] = h_gm[[grp_col, "influence", "total_score", "ci"]].to_dict("records")

        km_rows = []
        if not df_f.empty:
            sci_map_all = dict(zip(zip(self.adv_song_ci["singer"], self.adv_song_ci["song"]), self.adv_song_ci["ci_song"]))
            df_ep_f, _ = asa.segment_song_lifecycle_episodes(df_f, sci_map_all, max_month=self.max_regular_month)
            if not df_ep_f.empty:
                km_df = asa.build_kaplan_meier_baseline(df_ep_f, max_tau=self.max_regular_month)
                km_rows = (km_df if export_full else km_df.head(24)).to_dict("records")

        allowed_singers = set(df_sf["singer"].unique())
        quad_f = [r for r in self.get_bootstrap_payload()["quadrants"] if r["singer"] in allowed_singers]

        # End-month perspective survival forecast & 12M trajectories (follows all filters including Start/End Month!)
        m_end_t3 = int(filters["month_end"]) if filters.get("month_end") else self.max_regular_month
        pit_m = self.pit_song_details[self.pit_song_details["month_number"] == m_end_t3]
        pit_m = self.apply_filters(pit_m, {k: v for k, v in filters.items() if k not in ("month_start", "month_end")})
        pit_m = pit_m.sort_values("relative_score", ascending=False)
        fc_out = []
        traj_out = []
        for r in pit_m.itertuples():
            fc_out.append({
                "singer": r.singer, "song": r.song, "start_ym": r.start_ym, "episode_m": r.episode_m,
                "ci_song": r.ci_song, "p_surv_1m": r.p_surv_1m, "p_surv_3m": r.p_surv_3m, "p_surv_6m": r.p_surv_6m,
                "cond_expected_total_lifespan": r.expected_lifespan,
                "observed_rel_score": r.accumulated_relative_score,
                "expected_total_rel_score": r.expected_relative_score,
                "current_historical_rank": r.historical_rank,
                "expected_historical_rank": r.expected_historical_rank,
                "country": r.country, "language": r.language, "genre": r.genre, "group": r.group,
            })
            tr = self.pit_traj.get((r.singer, r.song, m_end_t3))
            if tr:
                traj_out.append({"singer": r.singer, "song": r.song, "surv_12m": tr["surv_12m"], "acc_score_12m": tr["acc_score_12m"]})

        m_ym_map = dict(zip(self.df_songs["month_number"], self.df_songs["ym"]))
        return {
            "end_ym": m_ym_map.get(m_end_t3, str(m_end_t3)),
            "genius_shock": gs_df.to_dict("records") if not gs_df.empty else [],
            "shock_explanations": shock_explanations,
            "ci_tables": ci_tables,
            "km_overall": km_rows,
            "forecast": fc_out,
            "trajectories": traj_out if export_full else traj_out[:5],
            "quadrants": quad_f,
            "options": self.get_interconnected_options(filters),
        }

    def get_supplementary_info(self, filters):
        """Tab 6: Supplementary Information (monthly details 2 line charts, song_info, year_distribution)."""
        reg_months = sorted(self.df_songs[self.df_songs["is_formal"]]["month_number"].unique().tolist())
        default_end = int(reg_months[-1]) if reg_months else self.max_regular_month
        default_start = int(reg_months[max(0, len(reg_months) - 60)]) if reg_months else 1

        m_start = float(filters["month_start"]) if filters.get("month_start") else float(default_start)
        m_end = float(filters["month_end"]) if filters.get("month_end") else float(default_end)
        top_n = int(filters.get("top_n") or 10)
        export_full = str(filters.get("export_full", "")).lower() in ("1", "true", "yes")
        song_q = str(filters.get("song_search", "")).strip().lower()

        df_md = self.df_monthly_details
        axis_df = self.df_songs[
            (self.df_songs["is_formal"])
            & (self.df_songs["month_number"] >= m_start)
            & (self.df_songs["month_number"] <= m_end)
        ][["month_number", "ym"]].drop_duplicates().sort_values("month_number")
        axis_mns = [int(x) for x in axis_df["month_number"].tolist()]
        axis_yms = axis_df["ym"].tolist()

        line_singer_score = {"x": axis_yms, "series": []}
        line_acc_rel = {"x": axis_yms, "series": []}
        md_opts = {"country": [], "language": [], "group": [], "genre": [], "singer": []}

        if df_md is not None and not df_md.empty:
            # Restrict to formal integer months within [m_start, m_end] for smooth monthly line charts
            sub_t = df_md[
                (df_md["Month Number"] >= m_start)
                & (df_md["Month Number"] <= m_end)
                & (df_md["Month"] >= 1)
                & (df_md["Month"] <= 12)
                & (df_md["Month"] % 1 == 0)
            ]

            dim_cols = [("country", "country"), ("language", "language"), ("group", "group"), ("genre", "genre"), ("singer", "Singer")]
            for tk, tcol in dim_cols:
                s_opt = sub_t
                for ok, ocol in dim_cols:
                    if ok == tk:
                        continue
                    vs = _parse_multi(filters.get(ok))
                    if vs:
                        s_opt = s_opt[s_opt[ocol].isin(vs)]
                md_opts[tk] = sorted([str(x) for x in s_opt[tcol].dropna().unique() if str(x).strip() != ""])

            sub = sub_t
            for k, col in dim_cols:
                vs = _parse_multi(filters.get(k))
                if vs:
                    sub = sub[sub[col].isin(vs)]

            if not sub.empty and axis_mns:
                # Top N singers by highest Singer Score in window
                top_sc_df = (
                    sub.sort_values(["Singer Score", "Accumulated Relative Score", "Month Number"], ascending=[False, False, False])
                    .drop_duplicates(subset=["Singer"], keep="first")
                    .sort_values(["Singer Score", "Accumulated Relative Score", "Singer"], ascending=[False, False, True])
                )
                top_sc_singers = (top_sc_df if export_full else top_sc_df.head(top_n))["Singer"].tolist()

                # Top N singers by highest Accumulative Related Score in window
                top_acc_df = (
                    sub.sort_values(["Accumulated Relative Score", "Singer Score", "Month Number"], ascending=[False, False, False])
                    .drop_duplicates(subset=["Singer"], keep="first")
                    .sort_values(["Accumulated Relative Score", "Singer Score", "Singer"], ascending=[False, False, True])
                )
                top_acc_singers = (top_acc_df if export_full else top_acc_df.head(top_n))["Singer"].tolist()

                needed = set(top_sc_singers) | set(top_acc_singers)
                sub_need = sub[sub["Singer"].isin(needed)]
                sc_lookup = {}
                acc_lookup = {}
                for r in sub_need.to_dict("records"):
                    mk = (r["Singer"], int(round(float(r["Month Number"]))))
                    sc_lookup[mk] = int(round(float(r["Singer Score"])))
                    acc_lookup[mk] = round(float(r["Accumulated Relative Score"]), 2)

                for sn in top_sc_singers:
                    ys = [sc_lookup.get((sn, m), None) for m in axis_mns]
                    line_singer_score["series"].append({"name": sn, "y": ys})

                for sn in top_acc_singers:
                    ys = [acc_lookup.get((sn, m), None) for m in axis_mns]
                    line_acc_rel["series"].append({"name": sn, "y": ys})

        # Filter song_info_main
        si_rows = []
        if self.song_info_main is not None and not self.song_info_main.empty:
            si = self.song_info_main.copy()
            col_map = {"country": "國家", "language": "語言", "group": "組合", "singer": "歌手"}
            for fk, scol in col_map.items():
                vs = _parse_multi(filters.get(fk))
                if vs and scol in si.columns:
                    if fk == "singer":
                        duo_matches = {d for d, mems in self.duo_map.items() if any(m in vs for m in mems)}
                        si = si[si[scol].astype(str).isin(set(vs) | duo_matches)]
                    else:
                        si = si[si[scol].astype(str).isin(vs)]
            vs_g = _parse_multi(filters.get("genre"))
            if vs_g and "類型" in si.columns:
                si = si[si["類型"].astype(str).apply(lambda t: any(g == t or t.endswith("-" + g) for g in vs_g))]
            if song_q:
                si = si[
                    si["歌曲"].astype(str).str.lower().str.contains(song_q, na=False)
                    | si["歌手"].astype(str).str.lower().str.contains(song_q, na=False)
                ]
            si_rows = si.fillna("").to_dict("records")

        m_ym_map = dict(zip(self.df_songs["month_number"], self.df_songs["ym"]))
        return {
            "window": {
                "month_start": int(m_start),
                "month_end": int(m_end),
                "start_ym": m_ym_map.get(int(m_start), str(int(m_start))),
                "end_ym": m_ym_map.get(int(m_end), str(int(m_end))),
            },
            "line_singer_score": line_singer_score,
            "line_acc_rel": line_acc_rel,
            "song_info": {
                "main": si_rows,
                "by_app_year": self.song_info_by_app_year,
                "by_rel_year": self.song_info_by_rel_year,
            },
            "year_dist": self.year_dist,
            "options": md_opts,
        }
