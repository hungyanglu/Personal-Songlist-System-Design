"""
====================================================================================================
Build Public-Facing Standalone HTML Dashboard (build_public_dashboard.py)
====================================================================================================
Builds a clean, read-only PUBLIC version (`dashboard_public.html`) containing ONLY Tabs 1–6:
  1. Main Dashboard
  2. Historical & Trends
  3. Advanced Stats
  4. Award Exhibition
  5. Song Summary & Details
  6. Supplementary Information

Strictly EXCLUDES:
  - Tab 7 (Data Entry & Staging)
  - Tab 8 (Data Entry Log)
  - Staging pipeline imports, embedded dimension staging tables, audit logs, and /api/staging/* shims
  - Local server "Refresh Data" button

Safe for public GitHub Pages deployment (e.g., rename/redirect index.html -> dashboard_public.html).
"""

import base64
import gzip
import json
import math
import os
import re
import numpy as np
import plotly

import advanced_song_analytics as asa
from dashboard_data_engine import DashboardEngine


def _sanitize_json(obj):
    if isinstance(obj, float):
        return None if (math.isnan(obj) or math.isinf(obj)) else obj
    if isinstance(obj, dict):
        return {k: _sanitize_json(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_sanitize_json(v) for v in obj]
    return obj

PLOTLY_JS_PATH = os.path.join(os.path.dirname(plotly.__file__), "package_data", "plotly.min.js")


def generate_public_ui_html(src_path="dashboard_ui.html", dst_path="dashboard_ui_public.html"):
    """Create a clean 6-tab public copy of dashboard_ui.html with Tab 7 & Tab 8 completely stripped."""
    with open(src_path, "r", encoding="utf-8") as f:
        html = f.read()

    # 1. Remove local-only Refresh Data button from header
    html = re.sub(r'\s*<button class="btn-refresh"[^>]*>.*?</button>', "", html)

    # 2. Remove Tab 7 and Tab 8 nav buttons
    html = re.sub(r'\s*<button onclick="switchTab\(\'tab7\', this\)">.*?</button>', "", html)
    html = re.sub(r'\s*<button onclick="switchTab\(\'tab8\', this\)">.*?</button>', "", html)

    # 3. Remove Tab 7, Tab 8 panes, staging modals, and datalists
    html = re.sub(
        r'\s*<!-- TAB 7: DATA ENTRY & STAGING.*?<datalist id="dlLabels"></datalist>',
        "\n</div>",
        html,
        flags=re.S,
    )

    # 4. Remove initTab7() and refreshTab8() calls from initDashboard()
    html = html.replace("  await initTab7();\n", "")
    html = html.replace("  await refreshTab8();\n", "")

    # 5. Remove Tab 7 & Tab 8 JS sections while keeping DOMContentLoaded listener
    html = re.sub(
        r'// =========================================================================\s*// TAB 7:.*?window\.addEventListener\("DOMContentLoaded", initDashboard\);',
        'window.addEventListener("DOMContentLoaded", initDashboard);',
        html,
        flags=re.S,
    )

    # 6. Update page title for clarity
    html = html.replace(
        "<title>My Songlist Analytics Dashboard</title>",
        "<title>My Songlist Analytics Dashboard (Public)</title>",
    )

    with open(dst_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[OK] Generated {dst_path} (6 public tabs only, zero Tab 7/8 code)")
    return html


def main():
    print("Loading DashboardEngine for Public Build from:", end=" ")
    eng = DashboardEngine()
    print(eng.data_source)
    boot = _sanitize_json(eng.get_bootstrap_payload())

    main_by_month = {}
    for m in boot["months"][-24:]:
        mn = m["month_number"]
        main_by_month[str(mn)] = _sanitize_json(eng.get_main_dashboard(mn, {}))

    t2_default = _sanitize_json(eng.get_historical_trends({}))
    t3_default = _sanitize_json(eng.get_advanced_stats({}))
    t6_default = _sanitize_json(eng.get_supplementary_info({}))
    md_compact = []
    if hasattr(eng, "df_monthly_details") and eng.df_monthly_details is not None and not eng.df_monthly_details.empty:
        md_formal = eng.df_monthly_details[
            (eng.df_monthly_details["Month"] >= 1)
            & (eng.df_monthly_details["Month"] <= 12)
            & (eng.df_monthly_details["Month"] % 1 == 0)
        ]
        md_cols = ["Singer", "Month Number", "ym", "Singer Score", "Accumulated Relative Score", "country", "language", "genre", "group"]
        md_compact = _sanitize_json(md_formal[[c for c in md_cols if c in md_formal.columns]].to_dict("records"))

    raw_cols = ["singer", "song", "month_number", "year", "month", "ym", "cal_ym", "is_formal",
                "singer_score", "lyrics", "melody", "memory", "feeling",
                "original_score", "relative_score", "relative_score_4d", "reward", "acc_rel_excel", "label",
                "country", "language", "genre", "group", "type"]
    raw_df = eng.df_songs[raw_cols].copy()
    if hasattr(eng, "df_award_noms") and not eng.df_award_noms.empty:
        s_meta = eng.df_singers.groupby("singer")[["country", "language", "genre", "group", "type"]].first().to_dict("index")
        nom_list = []
        for nr in eng.df_award_noms.itertuples():
            sn = str(nr.singer).strip()
            mt = s_meta.get(sn, {"country": "", "language": "", "genre": "", "group": "single", "type": ""})
            nom_list.append({
                "singer": sn, "song": "", "month_number": int(nr.month_number),
                "year": int(nr.year), "month": 14.0, "ym": f"{int(nr.year)}/14",
                "cal_ym": int(nr.year) * 12 + 14, "is_formal": False,
                "singer_score": 0.0, "lyrics": 0.0, "melody": 0.0, "memory": 0.0, "feeling": 0.0,
                "original_score": 0.0, "relative_score": 0.0, "relative_score_4d": 0.0, "reward": 0.0, "acc_rel_excel": 0.0, "label": "年",
                "country": mt["country"], "language": mt["language"],
                "genre": mt["genre"], "group": mt["group"], "type": mt["type"],
            })
        if nom_list:
            raw_df = __import__("pandas").concat([raw_df, __import__("pandas").DataFrame(nom_list)], ignore_index=True)
    raw_rows = _sanitize_json(raw_df.to_dict("records"))
    duo_map = _sanitize_json(eng.duo_map)

    valid_ci = eng.df_songs_only.dropna(subset=["singer_score", "lyrics", "melody", "memory", "feeling"])

    def _all_grp_ci(col):
        s_lvl = valid_ci.groupby([col, "singer", "song"])[["singer_score", "lyrics", "melody", "memory", "feeling"]].mean().reset_index()
        recs = []
        for gn, grp in s_lvl.groupby(col):
            xb = np.array([grp["singer_score"].mean(), grp["lyrics"].mean(), grp["melody"].mean(), grp["memory"].mean(), grp["feeling"].mean()])
            mu = float(np.dot(xb, asa.WEIGHTS))
            var = float(np.dot((xb - mu) ** 2, asa.WEIGHTS) / asa.DENOM_UNBIASED)
            ci = 1.0 - (math.sqrt(max(var, 0.0)) / mu if mu > 0 else 0.0)
            recs.append({col: gn, "unique_songs": len(grp), "mu": round(mu, 2), "ci": round(ci, 4)})
        return sorted(recs, key=lambda x: x["ci"], reverse=True)

    all_ci = _sanitize_json({
        "singers": eng.adv_singer_ci[["singer", "unique_songs", "mu_singer", "ci_singer"]].to_dict("records"),
        "songs": eng.adv_song_ci[["singer", "song", "appearances", "mu_song", "ci_song"]].to_dict("records"),
        "countries": _all_grp_ci("country"),
        "types": _all_grp_ci("type"),
    })

    # Generate/refresh clean 6-tab dashboard_ui_public.html if admin dashboard_ui.html is present
    if os.path.exists("dashboard_ui.html"):
        html = generate_public_ui_html("dashboard_ui.html", "dashboard_ui_public.html")
    else:
        with open("dashboard_ui_public.html", "r", encoding="utf-8") as f:
            html = f.read()

    with open(PLOTLY_JS_PATH, "r", encoding="utf-8") as f:
        plotly_js = f.read()

    # Reuse the Tabs 1-6 fetch shim from build_standalone_dashboard.py, stripping the /api/staging/ block
    with open("build_standalone_dashboard.py", "r", encoding="utf-8") as f:
        src_bsd = f.read()
    m_shim = re.search(r'fetch_shim = """(.*?)"""', src_bsd, flags=re.S)
    if not m_shim:
        raise RuntimeError("Could not extract fetch_shim from build_standalone_dashboard.py")
    public_shim = re.sub(
        r'\s*// --- OFFLINE STANDALONE SHIM FOR TAB 7 & TAB 8.*?if \(url\.startsWith\("/api/reload"\)\)',
        '\n    if (url.startsWith("/api/reload"))',
        m_shim.group(1),
        flags=re.S,
    )
    public_shim = public_shim.replace(
        "window.fetch = async function(url, opts) {",
        "window.fetch = async function(url, opts) {\n    if (window.__STANDALONE_READY) await window.__STANDALONE_READY;",
        1,
    )

    # Bundle and gzip-compress all embedded JSON payloads (100% lossless, shrinks ~22 MB JSON to ~2-3 MB)
    payload_bundle = {
        "STANDALONE_BOOT": boot,
        "STANDALONE_MAIN": main_by_month,
        "STANDALONE_T2": t2_default,
        "STANDALONE_T3": t3_default,
        "STANDALONE_T6": t6_default,
        "STANDALONE_MD": md_compact,
        "STANDALONE_RAW": raw_rows,
        "STANDALONE_DUO": duo_map,
        "STANDALONE_CI": all_ci,
        "STANDALONE_TRAJ": {f"{k[0]}||{k[1]}||{k[2]}": [v["surv_12m"], v["acc_score_12m"]] for k, v in eng.pit_traj.items()},
    }
    raw_json_bytes = json.dumps(
        payload_bundle, ensure_ascii=False, allow_nan=False, separators=(",", ":"), default=str
    ).encode("utf-8")
    gz_b64 = base64.b64encode(gzip.compress(raw_json_bytes, compresslevel=9)).decode("ascii")
    print(f"[INFO] Embedded JSON compressed: {len(raw_json_bytes)/1e6:.2f} MB -> {len(gz_b64)/1e6:.2f} MB (gzip+base64)")

    decompress_loader = """
window.STANDALONE_MODE = true;
window.PUBLIC_MODE = true;
window.__STANDALONE_READY = (async () => {
  const b64 = document.getElementById("standalone-gz-data").textContent.trim();
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  const ds = new DecompressionStream("gzip");
  const stream = new Blob([bytes]).stream().pipeThrough(ds);
  const text = await new Response(stream).text();
  const data = JSON.parse(text);
  Object.assign(window, data);
  document.getElementById("standalone-gz-data").remove();
})();
"""

    inline_data_script = (
        '<script id="standalone-gz-data" type="application/octet-stream">'
        + gz_b64
        + "</script>\n<script>"
        + plotly_js
        + "\n"
        + decompress_loader
        + "\n</script>"
    )

    html = html.replace('<script src="/plotly.min.js"></script>', inline_data_script)
    html = html.replace("let BOOT = null;", public_shim + "\nlet BOOT = null;")
    html = html.replace(
        'window.addEventListener("DOMContentLoaded", initDashboard);',
        'window.addEventListener("DOMContentLoaded", async () => { if (window.__STANDALONE_READY) await window.__STANDALONE_READY; await initDashboard(); });',
    )

    out_file = "dashboard_public.html"
    with open(out_file, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[OK] Built {out_file} ({os.path.getsize(out_file)/1e6:.2f} MB) — Public 6-tab version ready for GitHub Pages!")


if __name__ == "__main__":
    main()
