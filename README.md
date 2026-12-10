# My Songlist — Longitudinal Music Analytics System

A 15-year (2011–2026) longitudinal music evaluation, relational database, statistical modeling, and interactive analytics dashboard covering **2,200+ songs**, **4,270+ monthly appearance records**, and **five weighted quality dimensions** (*Singer 15%*, *Lyrics 10%*, *Melody 15%*, *Memory 20%*, *Feeling 40%*).

> **Live Public Dashboard**: [**Open Interactive Dashboard (GitHub Pages)**](https://hungyanglu.github.io/Personal-Songlist-System-Design/dashboard_public.html)  
> Direct URL: https://hungyanglu.github.io/Personal-Songlist-System-Design/dashboard_public.html  
> *(100% self-contained with all 6 public interactive tabs — you can also download `dashboard_public.html` and double-click it offline.)*

---

## 1. Analytical Architecture (4 Statistical & ML Stages)

1. **Macro Environment — Rolling Z-Score Shock Detection**: Detects historical scoring regime shifts and unusual monthly deviations relative to rolling historical windows (`advanced_song_analytics.py`), paired with sequential homogeneous-window normalization using Levene's test, two-sample t-test, and one-way ANOVA (`converge_and_update_scores.py`).
2. **Entity Quality — Hierarchical Consistency Index (CI)**: Measures weighted multi-dimensional balance across the 5 criteria at song, singer, country, and genre levels ($CI = 1 - CV = 1 - \sigma/\mu$).
3. **Feature Geometry — 10D Standardized Space + K-Means + k-NN**: Segments artists into behavioral quadrants/archetypes (K-Means + PCA) and retrieves the $k=50$ closest historical song peers in standardized 10D feature space.
4. **Future Trajectory — Bayesian-Smoothed Local k-NN Survival Analysis**: Estimates conditional survival probabilities $\hat{S}(t_0 + k \mid T > t_0, \mathbf{x})$ at 1-month, 1-year, and 3-year horizons, expected remaining lifespan, and dormant song comeback probabilities (`gap_dormant_survival_analytics.py`).

---

## 2. Six-Layer Dataset Relationship Architecture

All datasets flow strictly downward from **Layer 1 (11 Dimension Tables)** through **Layer 6 (Dashboard)**:

```text
Layer 1: 11 Dimension Tables (.xlsx / .sql)
   │
   ▼
Layer 2: Python Fixed-Point Convergence (converge_and_update_scores.py)
   ├── sequential_horizon_normalization(intermediate).sql
   │     ├── dbo.monthly_homo_window (173 monthly homogeneity windows)
   │     └── dbo.step_score_python_normalization (4,270 row-level normalized scores)
   └── singer score each month.sql / .xlsx (4 views: monthly singer score progression)
   │
   ▼
Layer 3: Core Step Score Table
   └── step_score_table.sql / musik original grade calculation.xlsx
         ├── dbo.v_monthly_homo_window (audit view of monthly windows)
         └── dbo.v_step_score_table    ◄── CENTRAL HUB FOR LAYERS 4, 5A, 5B
   │
   ├──► Layer 4: Annual, Monthly, Outstanding & 4-Horizon Historical Rankings (15 SQL Views)
   │       ├── annual_singer/song/genre/country_ranking.sql (4 views)
   │       ├── monthly_song_statistics.sql & query_outstanding_songs.sql (6 views)
   │       └── historical_song/singer/genre/country_ranking.sql + historical_rankings.xlsx (5 views)
   │
   ├──► Layer 5A: Final Reporting & Distribution Views (23 SQL Views + 4 Excel Workbooks)
   │       ├── award_summary.sql / .xlsx (10 views)
   │       ├── hall_of_fame.sql / .xlsx (6 views)
   │       ├── song_info.sql / .xlsx (3 views)
   │       └── year_distribution.sql / .xlsx (4 views)
   │
   ├──► Layer 5B: Python Statistical & ML Outputs (3 Excel Workbooks)
   │       ├── advanced_song_analytics.py         ──► advanced_song_analytics.xlsx
   │       ├── gap_dormant_survival_analytics.py  ──► gap_dormant_survival_2026_10.xlsx
   │       └── singer_quadrant_visualizations.py  ──► singer_quadrant_positions.xlsx
   │
   ▼
Layer 6: Public Analytics Dashboard (Tabs 1–6)
   ├── Live Server:  dashboard_data_engine.py + dashboard_app_public.py + dashboard_ui_public.html
   └── Static Web:   build_public_dashboard.py ──► dashboard_public.html (+ index.html)
```

### Complete Dataset Lineage Table

| Layer | Dataset / File | Upstream Source(s) | Downstream Consumer(s) |
| :--- | :--- | :--- | :--- |
| **Layer 1** | `musik original grade(dimension).xlsx/.sql` | Raw manual monthly song ratings (5 criteria + labels) | `converge_and_update_scores.py`, `singer score each month.sql`, `step_score_table.sql`, `annual_singer_ranking.sql`, `award_summary.sql` |
| **Layer 1** | `singer list(dimension).xlsx/.sql` | Artist metadata (country, language, genre, group/single) | `converge_and_update_scores.py`, `singer score each month.sql`, `step_score_table.sql`, `annual_singer_ranking.sql`, `historical_singer/genre_ranking.sql`, `song_info.sql` |
| **Layer 1** | `song list(dimension).xlsx/.sql` | Song release years and catalog metadata | `song_info.sql` |
| **Layer 1** | `duo list(dimension).xlsx/.sql` | Collaboration/group-to-member expansion mapping | `converge_and_update_scores.py`, `singer score each month.sql`, `step_score_table.sql`, `annual_singer_ranking.sql`, `historical_singer/genre_ranking.sql`, `song_info.sql`, `dashboard_data_engine.py` |
| **Layer 1** | `month-number(dimension).xlsx/.sql` | Calendar `(year, month)` to sequential `month_number` mapping | `converge_and_update_scores.py`, `singer score each month.sql`, `step_score_table.sql`, `historical_singer_ranking.sql`, `song_info.sql`, `dashboard_data_engine.py` |
| **Layer 1** | `label-reward-score(dimension).xlsx/.sql` | Award/event label bonus points lookup | `converge_and_update_scores.py`, `singer score each month.sql`, `step_score_table.sql` |
| **Layer 1** | `singer score advancement(dimension).xlsx/.sql` | Cumulative relative score → Singer Score advancement tiers | `converge_and_update_scores.py`, `singer score each month.sql` |
| **Layer 1** | `award list(dimension).xlsx/.sql` | Annual/semi-annual award winners & nominees | `annual_singer_ranking.sql`, `historical_singer_ranking.sql`, `award_summary.sql`, `hall_of_fame.sql`, `dashboard_data_engine.py` |
| **Layer 1** | `special award(dimension).xlsx/.sql` | Special Contribution award records | `award_summary.sql` (`v_award_special_contribution`), `dashboard_data_engine.py` |
| **Layer 1** | `hall of fame-singer(dimension).xlsx/.sql` | Inducted Hall of Fame singers | `hall_of_fame.sql` |
| **Layer 1** | `hall of fame-song(dimension).xlsx/.sql` | Inducted Hall of Fame songs | `hall_of_fame.sql` |
| **Layer 2** | `sequential_horizon_normalization(intermediate).sql` | Generated by `converge_and_update_scores.py` from Layer 1 dims | Creates `dbo.monthly_homo_window` & `dbo.step_score_python_normalization` → consumed by `singer score each month.sql` & `step_score_table.sql` |
| **Layer 2** | `singer score each month.sql` / `.xlsx` *(4 views)* | Layer 1 dims + `step_score_python_normalization` | `dashboard_data_engine.py` (Tab 6 monthly score trends & download) |
| **Layer 3** | `step_score_table.sql` / `musik original grade calculation.xlsx` *(2 views)* | Layer 1 dims + Layer 2 `monthly_homo_window` & `step_score_python_normalization` | **Central hub**: all Layer 4 views, `hall_of_fame.sql`, `song_info.sql`, `year_distribution.sql`, all 3 Layer 5B ML scripts, `dashboard_data_engine.py` |
| **Layer 4** | `annual_{singer,song,genre,country}_ranking.sql` *(4 views)* | `v_step_score_table` + Layer 1 dims | `award_summary.sql`, `year_distribution.sql` |
| **Layer 4** | `monthly_song_statistics.sql` & `query_outstanding_songs.sql` *(6 views)* | `v_step_score_table` | Analytical SQL queries & monthly summary verification |
| **Layer 4** | `historical_{song,singer,genre,country}_ranking.sql` / `historical_rankings.xlsx` *(5 views)* | `v_step_score_table` + Layer 1 dims | `hall_of_fame.sql`, `song_info.sql`, `dashboard_data_engine.py` (Tabs 1, 2, 5) |
| **Layer 5A** | `award_summary.sql` / `.xlsx` *(10 views)* | `musik_original_grade`, `award_list`, `special_award`, `v_annual_song/singer_ranking` | `dashboard_data_engine.py` (Tab 4 Award Exhibition) |
| **Layer 5A** | `hall_of_fame.sql` / `.xlsx` *(6 views)* | `v_step_score_table`, `v_historical_singer/song_ranking`, HOF dims, `award_list` | `dashboard_data_engine.py` (Tab 4 Hall of Fame & Qualifiers) |
| **Layer 5A** | `song_info.sql` / `.xlsx` *(3 views)* | `v_step_score_table`, `v_historical_song_ranking`, `song_list`, `singer_list`, `duo_list`, `month_number` | `dashboard_data_engine.py` (Tab 6 Song Info & download) |
| **Layer 5A** | `year_distribution.sql` / `.xlsx` *(4 views)* | `v_step_score_table`, `v_annual_song_ranking`, `v_annual_singer_ranking` | `dashboard_data_engine.py` (Tab 6 Year Distribution & download) |
| **Layer 5B** | `advanced_song_analytics.xlsx` | `advanced_song_analytics.py` reading `musik original grade calculation.xlsx` + `duo list(dimension).xlsx` | `dashboard_data_engine.py` (Tabs 2, 3, 5: Genius Shock, CI, KM, 10D k-NN, Local Survival, K-Means) |
| **Layer 5B** | `gap_dormant_survival_2026_10.xlsx` | `gap_dormant_survival_analytics.py` reading `musik original grade calculation.xlsx` | `dashboard_data_engine.py` (Tabs 3 & 5: dormant song comeback survival forecasts) |
| **Layer 5B** | `singer_quadrant_positions.xlsx` | `singer_quadrant_visualizations.py` reading `musik original grade calculation.xlsx` + `duo list(dimension).xlsx` | `dashboard_data_engine.py` (Tab 3: Singer Quadrant PCA / Quality-Impact plot) |
| **Layer 6** | `dashboard_public.html` (+ `index.html`) | Built by `build_public_dashboard.py` from `dashboard_data_engine.py` + `dashboard_ui_public.html` | Public GitHub Pages & offline single-file interactive dashboard |

---

## 3. Data Sources for Each Dashboard Tab (Public 6-Tab Version)

`dashboard_data_engine.py` automatically queries **Microsoft SQL Server (`.\SQLEXPRESS / Songlist`)** when available, and seamlessly falls back to **local Excel workbooks** when SQL Server is not installed. Layer 5B ML results are always loaded from their precomputed Excel outputs.

| Dashboard Tab | Core Content & Interactive Features | Primary SQL Server Source(s) | Excel Fallback / ML Source(s) |
| :--- | :--- | :--- | :--- |
| **1. Main Dashboard** | Monthly KPIs, song/singer/genre/country scoreboards for any selected month, cross-filterable by country, language, group, genre, singer, and song | `dbo.v_step_score_table`, `dbo.duo_list`, `dbo.award_list`, `dbo.month_number` | `musik original grade calculation.xlsx` (`逐步積分表`), `duo list(dimension).xlsx`, `award list(dimension).xlsx`, `month-number(dimension).xlsx` |
| **2. Historical & Trends** | Multi-horizon rankings (All-Time / 10Y / 5Y / 3Y / 1Y) for Songs, Singers, Genres & Countries; longitudinal score & appearance trends; point-in-time trajectories | `dbo.v_historical_song_ranking`, `dbo.v_historical_singer_ranking`, `dbo.v_historical_genre_ranking`, `dbo.v_historical_country_ranking`, `dbo.v_step_score_table` | `historical_rankings.xlsx`, `musik original grade calculation.xlsx` |
| **3. Advanced Stats** | Rolling Z-Score Genius Shock timeline, Hierarchical Consistency Index (Song / Singer / Country / Type), K-Means Singer Quadrants & PCA, Kaplan–Meier global survival curve, 10D k-NN peer retrieval, Bayesian Local Survival & Dormant Comeback predictions | `dbo.v_step_score_table`, `dbo.duo_list` *(for dynamic filtered CI & trajectories)* | **ML Workbooks (always loaded)**: `advanced_song_analytics.xlsx` (`天才震撼(Genius_Shock)`, `歌曲診斷(CI_song)`, `歌手診斷(CI_singer)`, `歌曲生存分析(KM)`, `2026年10月歌曲生存預測`, `歌手分群與KNN`), `singer_quadrant_positions.xlsx`, `gap_dormant_survival_2026_10.xlsx` |
| **4. Award Exhibition** | Hall of Fame Songs & Singers, HOF Singer Qualifiers, Special Contribution Awards, Monthly Outstanding Songs, Annual/Semi-Annual Best Song/Singer/Rookie/Most Improved Awards & Nominees | `dbo.v_hall_of_fame_song`, `dbo.v_hall_of_fame_singer`, `dbo.v_hall_of_fame_singer_qualifiers`, `dbo.special_award`, `dbo.v_award_monthly_outstanding_song`, `dbo.v_award_special_contribution`, `dbo.v_award_most_outstanding_song`, `dbo.v_award_best_song`, `dbo.v_award_half_year_best_song`, `dbo.v_award_best_rookie`, `dbo.v_award_progress_award`, `dbo.v_award_best_singer`, `dbo.v_award_rookie_nominees`, `dbo.v_award_mvp_nominees` | `hall_of_fame.xlsx`, `award_summary.xlsx`, `special award(dimension).xlsx`, `award list(dimension).xlsx` |
| **5. Song Summary & Details** | Individual song deep-dive: 5-dimension radar/profile, monthly score history, CI diagnostics, closest 10D k-NN historical peers, conditional survival curve, and dormant comeback forecast | `dbo.v_step_score_table`, `dbo.v_historical_song_ranking` | `musik original grade calculation.xlsx`, `historical_rankings.xlsx`, `advanced_song_analytics.xlsx`, `gap_dormant_survival_2026_10.xlsx` |
| **6. Supplementary Information** | (1) Top-10 5-Year Line Charts for Monthly Singer Score & Accumulated Relative Score; (2) Song Info Master + Appearance/Release Year Summaries; (3) Year Distribution stacked charts & tables (Counts & %) across 4 language/country dimensions; full `.xlsx` downloads | `dbo.v_singer_score_monthly_details`, `dbo.v_song_info`, `dbo.v_song_info_by_appearance_year`, `dbo.v_song_info_by_release_year`, `dbo.v_step_score_table` *(live year distribution aligned with `year_distribution.sql`)* | `singer score each month.xlsx` (`monthly details`), `song_info.xlsx`, `year_distribution.xlsx`, `singer list(dimension).xlsx` |

---

## 4. Quick Start

### Option A — View Directly (No Setup Required)
- **Live GitHub Pages Dashboard**: https://hungyanglu.github.io/Personal-Songlist-System-Design/dashboard_public.html *(or visit the root URL `index.html`, which auto-redirects to `dashboard_public.html`)*
- **Offline**: Download `dashboard_public.html` and double-click to open in Chrome, Edge, Firefox, or Safari.

### Option B — Run the Local Read-Only Web Server
```bash
pip install -r requirements.txt
python dashboard_app_public.py
```
Then open `http://localhost:8765` in your browser. If SQL Server (`.\SQLEXPRESS / Songlist`) is running, it connects live; otherwise it automatically runs in Excel Fallback mode.

### Option C — Rebuild the Public Single-File HTML
```bash
python build_public_dashboard.py
```
Outputs a lossless gzip-compressed `dashboard_public.html` (well under GitHub's 25 MB web upload limit) containing only Tabs 1–6.

### Option D — Re-run Full Statistical & SQL Pipeline (Correct Order)
1. **Dimension Excel → SQL** *(optional after editing dimension `.xlsx`)*:
   `python generate_fixed_dimension_sql.py`
2. **Layer 2–3 Fixed-Point Convergence & Homogeneous-Window Normalization**:
   `python converge_and_update_scores.py`
3. **Layer 5B Machine Learning & Survival Analytics**:
   - `python advanced_song_analytics.py`
   - `python gap_dormant_survival_analytics.py`
   - `python singer_quadrant_visualizations.py`
4. **SQL Server Deployment Order** *(create database `Songlist` first)*:
   - Run all 11 `*(dimension).sql` files
   - Run `sequential_horizon_normalization(intermediate).sql`
   - Run `singer score each month.sql`, then `step_score_table.sql`
   - Run the 4 `annual_*_ranking.sql`, `monthly_song_statistics.sql`, `query_outstanding_songs.sql`, and the 4 `historical_*_ranking.sql` files
   - Run `award_summary.sql`, `hall_of_fame.sql`, `song_info.sql`, `year_distribution.sql`
5. **Rebuild Dashboard**:
   `python build_public_dashboard.py`
