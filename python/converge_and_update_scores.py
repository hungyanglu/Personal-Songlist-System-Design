# -*- coding: utf-8 -*-
"""
converge_and_update_scores.py

1. Runs fixed-point convergence between:
   - Sequential Horizon Normalization (sequential_horizon_normalization.py algorithm:
     Levene's test, Student/Welch t-test, expanding One-Way ANOVA with bounded lookback B,
     alpha = 0.05, pooled mean/std, Z-score, standard normal CDF Percentile, and
     Relative Score = ROUND(15 * Percentile, 2) for unlabeled graded song rows).
   - Monthly Singer Score progression & advancement (singer score each month.xlsx),
     preserving all genuine manual score changes and duo expansion via duo list(dimension).xlsx.

2. Updates Excel workbooks with the converged values & live 15*Percentile formulas:
   - singer score each month.xlsx (both sheets)
   - musik original grade calculation.xlsx (逐步積分表, 月度統計與同質窗口, and recalculates 逐年排名 via Excel COM)

3. Generates the new SQL intermediate table script:
   - sequential_horizon_normalization(intermediate).sql
     Creates and populates:
       * dbo.[monthly_homo_window] (173 rows - full Python monthly stats & horizon windows)
       * dbo.[step_score_python_normalization] (4,270 rows - full row-level Python normalization results)
"""

from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
import json
from pathlib import Path
import time
import numpy as np
from scipy import stats
import openpyxl

ROOT = Path(__file__).resolve().parent


def round_half_up(val, ndigits=2):
    d = val if isinstance(val, Decimal) else Decimal(str(val))
    q = Decimal("1." + "0" * ndigits) if ndigits > 0 else Decimal("1")
    res = float(d.quantize(q, rounding=ROUND_HALF_UP))
    return 0.0 if res == 0.0 else res


def fmt_dec(val):
    f = round(float(val), 1)
    return int(f) if f.is_integer() else f


def esc_sql(s):
    return str(s).replace("'", "''")


def sql_num(v):
    if v is None:
        return "NULL"
    return str(v)


def sql_str(s):
    if s is None or str(s).strip() == "":
        return "NULL"
    return f"N'{esc_sql(str(s).strip())}'"


def load_dimensions():
    # 1. month-number
    wb_mn = openpyxl.load_workbook(ROOT / "month-number(dimension).xlsx", data_only=True, read_only=True)
    month_timeline = []
    seen_mn = set()
    ym_by_mn = {}
    for r in wb_mn.active.iter_rows(min_row=2, values_only=True):
        if r[0] is None or r[1] is None or r[2] is None:
            continue
        yr, mo, mn = int(r[0]), round(float(r[1]), 1), round(float(r[2]), 1)
        if mn not in seen_mn:
            seen_mn.add(mn)
            month_timeline.append((mn, yr, mo))
            ym_by_mn[mn] = (yr, mo)
    wb_mn.close()
    month_timeline.sort(key=lambda x: x[0])

    # 2. advancement conditions
    wb_adv = openpyxl.load_workbook(ROOT / "singer score advancement(dimension).xlsx", data_only=True, read_only=True)
    adv_req = {}
    for r in wb_adv.active.iter_rows(min_row=2, values_only=True):
        if r[0] is not None and r[1] is not None:
            adv_req[int(r[0])] = float(r[1])
    wb_adv.close()

    # 3. label-reward-score
    wb_lrs = openpyxl.load_workbook(ROOT / "label-reward-score(dimension).xlsx", data_only=True, read_only=True)
    label_map = {}
    for r in wb_lrs.active.iter_rows(min_row=2, values_only=True):
        if r[0] is not None:
            lbl = str(r[0]).strip()
            label_map[lbl] = (
                float(r[1]) if r[1] is not None else 0.0,
                float(r[2]) if r[2] is not None else 0.0,
            )
    wb_lrs.close()

    # 4. duo_list
    wb_dl = openpyxl.load_workbook(ROOT / "duo list(dimension).xlsx", data_only=True, read_only=True)
    duo_members = defaultdict(list)
    duo_meta = {}
    for r in wb_dl.active.iter_rows(min_row=2, values_only=True):
        if r[0] and r[1]:
            member = str(r[0]).strip()
            duo = str(r[1]).strip()
            if member not in duo_members[duo]:
                duo_members[duo].append(member)
            if duo not in duo_meta:
                duo_meta[duo] = int(r[2]) if r[2] is not None else 75
    wb_dl.close()

    # 5. singer_list
    wb_sl = openpyxl.load_workbook(ROOT / "singer list(dimension).xlsx", data_only=True, read_only=True)
    singer_meta = {}
    for r in wb_sl.active.iter_rows(min_row=2, values_only=True):
        if not r[1]:
            continue
        name = str(r[1]).strip()
        singer_meta[name] = {
            "score": int(r[2]) if r[2] is not None else 75,
            "country": str(r[3]).strip() if r[3] is not None else "",
            "language": str(r[4]).strip() if r[4] is not None else "",
            "gerne": str(r[5]).strip() if r[5] is not None else "",
            "group": str(r[6]).strip() if r[6] is not None else "",
        }
    wb_sl.close()

    # 6. Manual adjustments & debut months from existing singer score each month.xlsx
    wb_ssem = openpyxl.load_workbook(ROOT / "singer score each month.xlsx", data_only=True, read_only=True)
    manual_adj = {}
    first_app = {}
    initial_ssem_scores = {}
    for r in wb_ssem["monthly details"].iter_rows(min_row=2, values_only=True):
        if not r[0]:
            continue
        sg = str(r[0]).strip()
        mn = round(float(r[3]), 1)
        sc = int(r[4])
        initial_ssem_scores[(sg, mn)] = sc
        if sg not in first_app or mn < first_app[sg]:
            first_app[sg] = mn
        if r[9] == "Yes":
            manual_adj[(sg, mn)] = sc
    wb_ssem.close()

    return {
        "month_timeline": month_timeline,
        "ym_by_mn": ym_by_mn,
        "adv_req": adv_req,
        "label_map": label_map,
        "duo_members": duo_members,
        "duo_meta": duo_meta,
        "singer_meta": singer_meta,
        "manual_adj": manual_adj,
        "first_app": first_app,
        "initial_ssem_scores": initial_ssem_scores,
    }


def load_step_rows():
    wb = openpyxl.load_workbook(ROOT / "musik original grade calculation.xlsx", data_only=False, read_only=True)
    ws = wb["逐步積分表"]
    rows = []
    for r_idx, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        if not r[0]:
            continue
        singer = str(r[0]).strip()
        song = str(r[1]).strip() if r[1] is not None else ""
        mn = round(float(r[2]), 1)
        yr = int(r[3])
        mo = round(float(r[4]), 1)
        lyr = float(r[6]) if r[6] is not None else None
        mel = float(r[7]) if r[7] is not None else None
        mem = float(r[8]) if r[8] is not None else None
        fel = float(r[9]) if r[9] is not None else None
        lbl = str(r[10]).strip() if r[10] is not None and str(r[10]).strip() != "" else None
        rows.append({
            "excel_row": r_idx,
            "row_id": len(rows) + 1,
            "singer": singer,
            "song": song,
            "mn": mn,
            "year": yr,
            "month": mo,
            "lyrics": lyr,
            "melody": mel,
            "memory": mem,
            "feeling": fel,
            "label": lbl,
        })
    wb.close()
    return rows


def run_sequential_horizon(step_rows, ym_by_mn):
    """Exact sequential_horizon_normalization.py algorithm on integer-month graded songs."""
    data_by_month = defaultdict(list)
    for r in step_rows:
        if r["orig_score"] is not None:
            m_int = int(round(r["mn"]))
            data_by_month[m_int].append(r["orig_score"])

    months = sorted(data_by_month.keys())
    monthly_stats = {}
    for m_num in months:
        arr = np.array(data_by_month[m_num], dtype=float)
        n_m = len(arr)
        monthly_stats[m_num] = {
            "n": n_m,
            "mean": float(np.mean(arr)),
            "var": float(np.var(arr, ddof=1)) if n_m > 1 else 0.0,
            "std": float(np.std(arr, ddof=1)) if n_m > 1 else 0.0,
        }

    alpha = 0.05
    windows = {}
    month_test_log = {}
    B = months[0]
    for idx, t in enumerate(months):
        if idx == 0:
            windows[t] = [t]
            month_test_log[t] = {
                "adjacent_test": "N/A (Inaugural Month)",
                "adjacent_p": None,
                "anova_tests": 0,
                "break_detected": False,
                "break_month": None,
            }
            continue

        prev_m = months[idx - 1]
        s_t = data_by_month[t]
        s_prev = data_by_month[prev_m]
        _, p_lev = stats.levene(s_t, s_prev)
        eq_var = bool(p_lev >= alpha)
        _, p_t = stats.ttest_ind(s_t, s_prev, equal_var=eq_var)
        test_type = "Student's t-test" if eq_var else "Welch's t-test"

        if p_t < alpha:
            windows[t] = [t]
            B = t
            month_test_log[t] = {
                "adjacent_test": f"{test_type} (p={p_t:.4f} < 0.05)",
                "adjacent_p": round(float(p_t), 4),
                "anova_tests": 0,
                "break_detected": True,
                "break_month": prev_m,
            }
        else:
            curr_window = [prev_m, t]
            k = 2
            anova_count = 0
            break_found = False
            break_m = None
            while idx - k >= 0:
                cand = months[idx - k]
                if cand < B:
                    break
                test_groups = [data_by_month[months[idx - i]] for i in range(k + 1)]
                _, p_anova = stats.f_oneway(*test_groups)
                anova_count += 1
                if p_anova < alpha:
                    B = cand + 1
                    break_found = True
                    break_m = cand
                    break
                else:
                    curr_window.insert(0, cand)
                    k += 1
            windows[t] = curr_window
            month_test_log[t] = {
                "adjacent_test": f"{test_type} (p={p_t:.4f} >= 0.05)",
                "adjacent_p": round(float(p_t), 4),
                "anova_tests": anova_count,
                "break_detected": break_found,
                "break_month": break_m,
            }

    month_pool_stats = {}
    for t in months:
        win = windows[t]
        pool = []
        for wm in win:
            pool.extend(data_by_month[wm])
        arr = np.array(pool, dtype=float)
        mu = float(np.mean(arr))
        sd = float(np.std(arr, ddof=1)) if len(arr) > 1 else 1.0
        month_pool_stats[t] = {
            "window": win,
            "pool_size": len(arr),
            "mu_pool": mu,
            "sigma_pool": sd,
            "homo_window": f"[M{win[0]}..M{win[-1]}]",
        }

    homo_rows = []
    for t in months:
        yr, mo = ym_by_mn[float(t)]
        ms = monthly_stats[t]
        tl = month_test_log[t]
        ps = month_pool_stats[t]
        homo_rows.append({
            "month_number": float(t),
            "year": yr,
            "month": mo,
            "sample_size": ms["n"],
            "sample_mean": round(ms["mean"], 2),
            "sample_variance": round(ms["var"], 4),
            "sample_std": round(ms["std"], 4),
            "adjacent_test": tl["adjacent_test"],
            "adjacent_p": tl["adjacent_p"],
            "anova_tests": tl["anova_tests"],
            "break_detected": "Yes" if tl["break_detected"] else "No",
            "break_month": tl["break_month"],
            "window_start": ps["window"][0],
            "window_end": ps["window"][-1],
            "window_size": len(ps["window"]),
            "homo_window": ps["homo_window"],
            "pooled_sample_size": ps["pool_size"],
            "pooled_mean": round(ps["mu_pool"], 2),
            "pooled_std": round(ps["sigma_pool"], 4),
            "mu_raw": ps["mu_pool"],
            "sigma_raw": ps["sigma_pool"],
        })

    return month_pool_stats, homo_rows


def simulate_ssem(dims, step_rows):
    solo_singers = sorted(s for s in dims["singer_meta"] if s not in dims["duo_members"])
    m_rel_sum = defaultdict(float)
    for r in step_rows:
        rel = r["rel_score"]
        for member in dims["duo_members"].get(r["singer"], [r["singer"]]):
            m_rel_sum[(member, r["mn"])] = round(m_rel_sum[(member, r["mn"])] + rel, 2)

    state = {}
    for s in solo_singers:
        init_sc = dims["singer_meta"][s]["score"]
        state[s] = {
            "init_sc": init_sc,
            "sc": init_sc,
            "acc": 0.0,
            "adv": False,
            "ever_manual": False,
        }

    active_scores = {}
    matrix = {s: {} for s in solo_singers}
    details = []
    for mn, yr, mo in dims["month_timeline"]:
        for s in solo_singers:
            deb = dims["first_app"].get(s, 9999.0)
            if mn < deb:
                continue
            st = state[s]
            man_flag = "No"
            if (s, mn) in dims["manual_adj"]:
                st["sc"] = dims["manual_adj"][(s, mn)]
                st["acc"] = 0.0
                st["adv"] = False
                man_flag = "Yes"
                st["ever_manual"] = True
            elif st["adv"]:
                st["sc"] = min(100, st["sc"] + 1)
                st["acc"] = 0.0
                st["adv"] = False

            cur_sc = st["sc"]
            active_scores[(s, mn)] = cur_sc
            matrix[s][mn] = cur_sc

            mrel = round(m_rel_sum.get((s, mn), 0.0), 2)
            st["acc"] = round(st["acc"] + mrel, 2)
            cond = dims["adv_req"].get(cur_sc, 999999.0)
            adv_next = "Yes" if (st["acc"] >= cond and cur_sc < 100) else "No"
            st["adv"] = (adv_next == "Yes")

            details.append({
                "Singer": s,
                "Year": yr,
                "Month": fmt_dec(mo),
                "Month Number": fmt_dec(mn),
                "Singer Score": cur_sc,
                "Monthly Relative Score": mrel,
                "Accumulated Relative Score": st["acc"],
                "Advancement Condition": cond if cond < 999999.0 else None,
                "Advanced Next Month": adv_next,
                "Manually Changed": man_flag,
            })

    return active_scores, matrix, state, details


def compute_step_and_converge(dims, step_rows):
    active_scores = dict(dims["initial_ssem_scores"])
    for iteration in range(1, 10):
        # Step 1: Original score & progress
        by_song = defaultdict(list)
        for r in step_rows:
            if r["label"] is not None:
                r["singer_score"] = None
                r["orig_score"] = None
            else:
                sc = (
                    dims["duo_meta"].get(r["singer"])
                    or active_scores.get((r["singer"], r["mn"]))
                    or dims["singer_meta"].get(r["singer"], {}).get("score", 75)
                )
                r["singer_score"] = sc
                if None not in (r["lyrics"], r["melody"], r["memory"], r["feeling"]):
                    r["orig_score"] = round(
                        sc * 0.15
                        + r["lyrics"] * 0.10
                        + r["melody"] * 0.15
                        + r["memory"] * 0.20
                        + r["feeling"] * 0.40,
                        2,
                    )
                else:
                    r["orig_score"] = None
            by_song[(r["singer"], r["song"])].append(r)

        # Progress & base rewards (matching SQL order & Excel order)
        for _, grp in by_song.items():
            grp.sort(key=lambda x: (x["mn"], x["row_id"]))
            prev_orig = None
            for idx, r in enumerate(grp):
                if r["label"] is not None:
                    r["progress"] = None
                    r["reward"] = dims["label_map"].get(r["label"], (0.0, 0.0))[0]
                elif r["orig_score"] is not None:
                    r["progress"] = round(r["orig_score"] - prev_orig, 2) if prev_orig is not None else None
                    fel = r["feeling"] or 0.0
                    rew = 0.0
                    if r["orig_score"] > 85.0 or fel > 90.0:
                        rew = 1.0
                    elif r["orig_score"] > 80.0 or fel > 85.0:
                        rew = 0.5
                    if r["progress"] is not None and r["progress"] > 0:
                        rew = round(rew + 0.5, 2)
                    r["reward"] = rew
                    prev_orig = r["orig_score"]
                else:
                    r["progress"] = None
                    r["reward"] = 0.0

        # Step 2: Run sequential horizon normalization
        pool_stats, homo_rows = run_sequential_horizon(step_rows, dims["ym_by_mn"])

        # Step 3: Standardized z, Percentile, and ROUND(15 * Percentile, 2)
        for r in step_rows:
            if r["label"] is not None:
                r["homo_window"] = None
                r["pooled_mean"] = None
                r["pooled_std"] = None
                r["z_score"] = None
                r["percentile"] = None
                r["proj_score"] = None
                r["rel_score"] = dims["label_map"].get(r["label"], (0.0, 0.0))[1]
            elif r["orig_score"] is not None:
                ps = pool_stats[int(round(r["mn"]))]
                mu = ps["mu_pool"]
                sd = ps["sigma_pool"]
                z = (r["orig_score"] - mu) / sd if sd > 0 else 0.0
                pct = float(stats.norm.cdf(z))
                pct_r = round_half_up(pct, 4)
                proj = round_half_up(Decimal("15") * Decimal(f"{pct_r:.4f}"), 2)
                r["homo_window"] = ps["homo_window"]
                r["pooled_mean"] = round(mu, 2)
                r["pooled_std"] = round(sd, 2)
                r["z_score"] = round(z, 4)
                r["percentile"] = pct_r
                r["proj_score"] = proj
                r["rel_score"] = proj
            else:
                r["homo_window"] = None
                r["pooled_mean"] = None
                r["pooled_std"] = None
                r["z_score"] = None
                r["percentile"] = None
                r["proj_score"] = None
                r["rel_score"] = 0.0

        # Cumulative score by (singer, song)
        for _, grp in by_song.items():
            grp.sort(key=lambda x: (x["mn"], x["row_id"]))
            cum = 0.0
            for r in grp:
                cum = round(cum + r["rel_score"], 2)
                r["cum_rel"] = cum

        # Step 4: Run SSEM simulation with updated rel_score
        new_active, matrix, state, details = simulate_ssem(dims, step_rows)
        diffs = sum(1 for k, v in new_active.items() if active_scores.get(k) != v)
        print(f"Convergence iter {iteration}: active singer score diffs = {diffs}")
        active_scores = new_active
        if diffs == 0:
            return homo_rows, matrix, state, details

    raise RuntimeError("Did not converge within 10 iterations!")


def write_ssem_excel(dims, matrix, state, details):
    wb = openpyxl.Workbook()
    ws_mat = wb.active
    ws_mat.title = "singer score each month"
    mat_hdr = [
        "Singer", "Country", "Language", "Gerne", "Group",
        "First Appearance", "Initial Score", "Latest Score",
        "Total Advancement Points", "Manually Changed",
    ]
    mn_keys = [item[0] for item in dims["month_timeline"]]
    for mn in mn_keys:
        mat_hdr.append(fmt_dec(mn))
    ws_mat.append(mat_hdr)

    solo_singers = sorted(s for s in dims["singer_meta"] if s not in dims["duo_members"])
    for s in solo_singers:
        meta = dims["singer_meta"][s]
        st = state[s]
        init_sc = st["init_sc"]
        latest_sc = st["sc"]
        deb = dims["first_app"].get(s)
        row = [
            s,
            meta["country"],
            meta["language"],
            meta["gerne"],
            meta["group"],
            fmt_dec(deb) if deb is not None else None,
            init_sc,
            latest_sc,
            latest_sc - init_sc,
            "Yes" if st["ever_manual"] else "No",
        ]
        for mn in mn_keys:
            row.append(matrix[s].get(mn))
        ws_mat.append(row)

    ws_det = wb.create_sheet("monthly details")
    det_hdr = [
        "Singer", "Year", "Month", "Month Number", "Singer Score",
        "Monthly Relative Score", "Accumulated Relative Score",
        "Advancement Condition", "Advanced Next Month", "Manually Changed",
    ]
    ws_det.append(det_hdr)
    for rec in details:
        ws_det.append([rec[h] for h in det_hdr])

    out = ROOT / "singer score each month.xlsx"
    wb.save(out)
    print(f"Saved updated {out.name} ({len(solo_singers)} singers, {len(details)} monthly detail rows)")


def update_musik_calc_excel(step_rows, homo_rows):
    path = ROOT / "musik original grade calculation.xlsx"
    wb = openpyxl.load_workbook(path)
    ws_step = wb["逐步積分表"]

    for r in step_rows:
        rx = r["excel_row"]
        ws_step.cell(rx, 6).value = r["singer_score"]
        ws_step.cell(rx, 12).value = r["orig_score"]
        # Live Excel formula using 15 * Percentile (Col Z) instead of logistic formula
        ws_step.cell(rx, 13).value = (
            f'=IF(K{rx}<>"",IFERROR(VLOOKUP(K{rx},\'label-reward-score\'!$A:$C,3,FALSE),0),'
            f'IF(AND(L{rx}<>"",ISNUMBER(Z{rx})),ROUND(15*Z{rx},2),0))'
        )
        ws_step.cell(rx, 14).value = r["progress"]
        ws_step.cell(rx, 15).value = r["reward"]
        ws_step.cell(rx, 16).value = (
            f'=IF(B{rx}="","",ROUND(SUMIFS($M$2:M{rx},$A$2:A{rx},A{rx},$B$2:B{rx},B{rx}),2))'
        )
        ws_step.cell(rx, 22).value = r["homo_window"]
        ws_step.cell(rx, 23).value = r["pooled_mean"]
        ws_step.cell(rx, 24).value = r["pooled_std"]
        ws_step.cell(rx, 25).value = r["z_score"]
        ws_step.cell(rx, 26).value = r["percentile"]

    tab_name = "月度統計與同質窗口"
    if tab_name in wb.sheetnames:
        wb.remove(wb[tab_name])
    ws_hw = wb.create_sheet(tab_name)
    hw_hdr = [
        "Month Number", "Year", "Month", "Sample Size (n_m)", "Sample Mean", "Sample Variance", "Sample Std",
        "Adjacent Test Result", "Adjacent p-value", "ANOVA Tests Count", "Boundary Break Detected", "Break Month",
        "Window Start Month", "Window End Month", "Window Size", "homo window",
        "Pooled Sample Size", "Pooled Mean (mu)", "Pooled Std (sigma)",
    ]
    ws_hw.append(hw_hdr)
    for h in homo_rows:
        ws_hw.append([
            fmt_dec(h["month_number"]), h["year"], fmt_dec(h["month"]),
            h["sample_size"], h["sample_mean"], h["sample_variance"], h["sample_std"],
            h["adjacent_test"], h["adjacent_p"], h["anova_tests"],
            h["break_detected"], h["break_month"],
            h["window_start"], h["window_end"], h["window_size"], h["homo_window"],
            h["pooled_sample_size"], h["pooled_mean"], h["pooled_std"],
        ])

    wb.save(path)
    wb.close()

    # Recalculate with Excel COM so Col M, Col P, and 逐年排名 cached values update 100%
    import win32com.client
    t0 = time.time()
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        com_wb = excel.Workbooks.Open(str(path))
        excel.CalculateFull()
        com_wb.Save()
        com_wb.Close(False)
    finally:
        excel.Quit()
    print(f"Updated & Excel-COM recalculated {path.name} in {time.time() - t0:.2f}s")


def write_intermediate_sql(step_rows, homo_rows):
    # Compute key_seq matching SQL:
    # ROW_NUMBER() OVER (PARTITION BY mn.[number], g.[singer] COLLATE BIN2, COALESCE(g.[song], N'') COLLATE BIN2,
    #                    COALESCE(NULLIF(TRIM(g.[label]), N''), N'') COLLATE BIN2 ORDER BY g.[lyrics], g.[melody], g.[memory], g.[feeling])
    by_k = defaultdict(list)
    for r in step_rows:
        k = (r["mn"], r["singer"], r["song"], r["label"] or "")
        by_k[k].append(r)

    ordered_for_seq = []
    for k, grp in by_k.items():
        grp.sort(key=lambda x: (
            -1e9 if x["lyrics"] is None else x["lyrics"],
            -1e9 if x["melody"] is None else x["melody"],
            -1e9 if x["memory"] is None else x["memory"],
            -1e9 if x["feeling"] is None else x["feeling"],
            x["row_id"],
        ))
        for seq_i, item in enumerate(grp, 1):
            item["key_seq"] = seq_i
            ordered_for_seq.append(item)

    lines = [
        "-- ==========================================================================",
        "-- Intermediate Precomputed Python Results Table",
        "-- (sequential_horizon_normalization(intermediate).sql)",
        "-- Stores the full precomputed outputs of sequential_horizon_normalization.py:",
        "--   1. dbo.[monthly_homo_window]: monthly statistics & homogeneous windows (173 rows)",
        "--   2. dbo.[step_score_python_normalization]: row-level Python standardization &",
        "--      15 * Percentile projection scores (4,270 rows)",
        "-- Compatible with Microsoft SQL Server (T-SQL / SSMS)",
        "-- ==========================================================================",
        "",
        "IF OBJECT_ID(N'dbo.[step_score_python_normalization]', N'U') IS NOT NULL",
        "    DROP TABLE dbo.[step_score_python_normalization];",
        "GO",
        "IF OBJECT_ID(N'dbo.[monthly_homo_window]', N'U') IS NOT NULL",
        "    DROP TABLE dbo.[monthly_homo_window];",
        "GO",
        "",
        "CREATE TABLE dbo.[monthly_homo_window] (",
        "    [month_number] DECIMAL(10, 1) NOT NULL PRIMARY KEY,",
        "    [year] INT NOT NULL,",
        "    [month] DECIMAL(10, 1) NOT NULL,",
        "    [sample_size] INT NOT NULL,",
        "    [sample_mean] FLOAT NOT NULL,",
        "    [sample_variance] FLOAT NOT NULL,",
        "    [sample_std] FLOAT NOT NULL,",
        "    [adjacent_test_result] NVARCHAR(100) NOT NULL,",
        "    [adjacent_p_value] FLOAT NULL,",
        "    [anova_tests_count] INT NOT NULL,",
        "    [boundary_break_detected] NVARCHAR(10) NOT NULL,",
        "    [break_month] INT NULL,",
        "    [window_start] INT NOT NULL,",
        "    [window_end] INT NOT NULL,",
        "    [window_size] INT NOT NULL,",
        "    [homo_window] NVARCHAR(50) NOT NULL,",
        "    [pooled_sample_size] INT NOT NULL,",
        "    [pooled_mean] FLOAT NOT NULL,",
        "    [pooled_std] FLOAT NOT NULL,",
        "    [pooled_mean_raw] FLOAT NOT NULL,",
        "    [pooled_std_raw] FLOAT NOT NULL",
        ");",
        "GO",
        "",
        "INSERT INTO dbo.[monthly_homo_window] (",
        "    [month_number], [year], [month], [sample_size], [sample_mean], [sample_variance], [sample_std],",
        "    [adjacent_test_result], [adjacent_p_value], [anova_tests_count], [boundary_break_detected], [break_month],",
        "    [window_start], [window_end], [window_size], [homo_window], [pooled_sample_size],",
        "    [pooled_mean], [pooled_std], [pooled_mean_raw], [pooled_std_raw]",
        ") VALUES",
    ]
    hw_vals = []
    for h in homo_rows:
        hw_vals.append(
            f"({h['month_number']:.1f},{h['year']},{h['month']:.1f},{h['sample_size']},"
            f"{h['sample_mean']},{h['sample_variance']},{h['sample_std']},"
            f"N'{esc_sql(h['adjacent_test'])}',{sql_num(h['adjacent_p'])},{h['anova_tests']},"
            f"N'{h['break_detected']}',{sql_num(h['break_month'])},"
            f"{h['window_start']},{h['window_end']},{h['window_size']},N'{esc_sql(h['homo_window'])}',"
            f"{h['pooled_sample_size']},{h['pooled_mean']},{h['pooled_std']},"
            f"{repr(h['mu_raw'])},{repr(h['sigma_raw'])})"
        )
    lines.append(",\n".join(hw_vals) + ";")
    lines.append("GO")
    lines.append("")
    lines.extend([
        "CREATE TABLE dbo.[step_score_python_normalization] (",
        "    [row_id] INT NOT NULL PRIMARY KEY,",
        "    [month_number] DECIMAL(10, 1) NOT NULL,",
        "    [singer] NVARCHAR(255) NOT NULL,",
        "    [song] NVARCHAR(255) NULL,",
        "    [label] NVARCHAR(255) NULL,",
        "    [key_seq] INT NOT NULL,",
        "    [year] INT NOT NULL,",
        "    [month] DECIMAL(10, 1) NOT NULL,",
        "    [singer_score] INT NULL,",
        "    [original_score] FLOAT NULL,",
        "    [homo_window] NVARCHAR(50) NULL,",
        "    [pooled_mean] FLOAT NULL,",
        "    [pooled_std] FLOAT NULL,",
        "    [z_score] FLOAT NULL,",
        "    [percentile] DECIMAL(10, 4) NULL,",
        "    [projection_score] DECIMAL(10, 2) NULL",
        ");",
        "GO",
        "CREATE INDEX [IX_pn_lookup] ON dbo.[step_score_python_normalization] ([month_number], [key_seq])",
        "    INCLUDE ([singer], [song], [label], [singer_score], [projection_score], [homo_window], [pooled_mean], [pooled_std], [z_score], [percentile]);",
        "GO",
        "",
    ])

    batch_size = 500
    for i in range(0, len(step_rows), batch_size):
        batch = step_rows[i : i + batch_size]
        lines.append(
            "INSERT INTO dbo.[step_score_python_normalization] ("
            "[row_id],[month_number],[singer],[song],[label],[key_seq],"
            "[year],[month],[singer_score],[original_score],"
            "[homo_window],[pooled_mean],[pooled_std],[z_score],[percentile],[projection_score]) VALUES"
        )
        b_vals = []
        for r in batch:
            b_vals.append(
                f"({r['row_id']},{r['mn']:.1f},{sql_str(r['singer'])},{sql_str(r['song'])},{sql_str(r['label'])},{r['key_seq']},"
                f"{r['year']},{r['month']:.1f},{sql_num(r['singer_score'])},{sql_num(r['orig_score'])},"
                f"{sql_str(r['homo_window'])},{sql_num(r['pooled_mean'])},{sql_num(r['pooled_std'])},"
                f"{sql_num(r['z_score'])},{sql_num(r['percentile'])},{sql_num(r['proj_score'])})"
            )
        lines.append(",\n".join(b_vals) + ";")
        lines.append("GO")

    out = ROOT / "sequential_horizon_normalization(intermediate).sql"
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Generated {out.name} ({len(homo_rows)} monthly rows, {len(step_rows)} step rows)")


def main():
    dims = load_dimensions()
    step_rows = load_step_rows()
    print(f"Loaded {len(step_rows)} step rows and {len(dims['manual_adj'])} manual adjustments.")
    homo_rows, matrix, state, details = compute_step_and_converge(dims, step_rows)
    write_ssem_excel(dims, matrix, state, details)
    update_musik_calc_excel(step_rows, homo_rows)
    write_intermediate_sql(step_rows, homo_rows)


if __name__ == "__main__":
    main()
