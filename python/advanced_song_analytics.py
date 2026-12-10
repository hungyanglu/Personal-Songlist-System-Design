"""
====================================================================================================
Advanced Song Analytics Engine (advanced_song_analytics.py)
====================================================================================================
Comprehensive Statistical Suite for Music Ranking & Trajectory Analysis:

1. Arbitrary Period Historical Song Rankings (Any 2 months: t1 to t2):
   - Computes cumulative relative score, appearances, average, and rank across any interval.
   - Includes ALL songs that appeared in the specified period (no appearance threshold).
   - Generates Excel results for 5 core benchmark periods:
     * 2011/11 - 2015/8 (Month 1 to 39)
     * 2015/9 - 2020/8 (Month 40 to 99)
     * 2018/2 - 2021/3 (Month 69 to 106)
     * 2020/9 - 2023/5 (Month 100 to 132)
     * 2023/6 - 2026/3 (Month 133 to 166)

2. Genius Shock Detection (Relative Score Based):
   - Monthly average relative score S_bar_t.
   - 12-month rolling baseline mean mu_12(t) and standard deviation sigma_12(t).
   - Z_shock(t) = (S_bar_t - mu_12(t)) / sigma_12(t).
   - Two-tailed p-value = 2 * (1 - Phi(|Z_shock|)).
   - Genius Shock Trigger: |Z_shock| > 1.96 (p < 0.05).

3. Hierarchical Latent Consistency Diagnostics (CI / CV for Song and Singer):
   - Component weights w = [0.15, 0.10, 0.15, 0.20, 0.40] for [Singer, Lyrics, Melody, Memory, Feeling].
   - Divisor: 1 - sum(w_i^2) = 0.745 (unbiased weighted variance).
   - Song: Averages 5 criteria across all N appearances -> mu_song -> sigma_song -> CV_song -> CI_song -> Percentile.
   - Singer (Duo Expanded & 2-Stage Hierarchical Aggregation):
     * Stage 1: Song-level consolidated average across appearances: bar_x_{j, i}^(song) = (1/N_j) sum x_{j, m, i}
     * Stage 2: Singer-level equal-weighted component mean: bar_x_i^(singer) = (1/M) sum bar_x_{j, i}^(song)
     * Stage 3: Weighted mean mu_singer, unbiased variance sigma_singer^2 / 0.745, CV_singer, CI_singer, and CI Percentile.
   - Covers ALL songs and ALL individual singers (including single appearances).

4. Kaplan-Meier Survival Analysis & Unified Local k-NN Prediction Engine:
   - Episode Segmentation: episodes separated by gaps > 12 months; T_m = t_last - t_first + 1.
   - Unified Local k-NN Weighted Estimator:
     S_hat_kNN(t0 + k | T > t0, z0) = prod_{t0 < ti <= t0 + k} (1 - d_wi / n_wi)
   - Dynamic Risk-Set Effective Sample Size Factor in Weighted Greenwood Variance:
     Var_hat_kNN(t0 + k | T > t0) = [S_hat_kNN]^2 * sum (d_wi / (n_wi * (n_wi - d_wi))) * (sum_{R_i} w_j^2 / n_wi)
   - Restricted Mean Survival Time (RMST): T_hat_RMST(tau | z0) = sum_{t=0}^{tau - 1} S_hat_kNN(t | z0)
   - Dedicated Excel Tab: Forecasts for all 53 songs in 2026/10 for:
     * Next month: 2026/11 (k = 1)
     * One year later: 2027/10 (k = 12)
     * Three years later: 2029/10 (k = 36)

5. Multi-Component K-Means & KNN Singer Categorization:
   - Duos expanded to individual members; features built via 2-stage singer aggregation.
   - 9D feature space standardized via Z-score scaling.
   - Archetype partitioning (Balanced Core Legends, Melodic/Vocal Virtuosos, Lyrical/Nostalgia Specialists, Emerging Hitmakers).
   - KNN inference for nearest established veteran peers and projected dynamics.

Exports to: advanced_song_analytics.xlsx (11 distinct tabs)
DOES NOT modify or overwrite any existing project files.
====================================================================================================
"""

import math
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import numpy as np
import pandas as pd
from scipy import stats
from scipy.optimize import minimize
from sklearn.cluster import KMeans
from sklearn.neighbors import NearestNeighbors
from sklearn.preprocessing import StandardScaler


# 5 Component Weights: [Singer, Lyrics, Melody, Memory, Feeling]
WEIGHTS = np.array([0.15, 0.10, 0.15, 0.20, 0.40], dtype=float)
DENOM_UNBIASED = 1.0 - np.sum(WEIGHTS ** 2)  # 0.745


def load_duo_mapping(duo_file="duo list(dimension).xlsx"):
    """Load duo list and map each duo string to its individual member names."""
    if not os.path.exists(duo_file):
        return {}
    wb = openpyxl.load_workbook(duo_file, data_only=True)
    ws = wb.active
    duo_map = {}
    for r in ws.iter_rows(values_only=True):
        if r and r[0] and r[1]:
            name = str(r[0]).strip()
            duo = str(r[1]).strip()
            duo_map.setdefault(duo, []).append(name)
    return duo_map


def load_data(step_score_file="musik original grade calculation.xlsx", duo_file="duo list(dimension).xlsx"):
    """Load step score table and return raw rows and duo-expanded singer rows."""
    wb = openpyxl.load_workbook(step_score_file, read_only=True, data_only=True)
    ws = wb['逐步積分表']
    rows = list(ws.iter_rows(values_only=True))
    duo_map = load_duo_mapping(duo_file)
    
    raw_song_data = []
    expanded_singer_data = []
    
    for r in rows[1:]:
        if not r or r[0] is None:
            continue
        singer = str(r[0]).strip() if r[0] else ""
        song = str(r[1]).strip() if r[1] else ""
        m_num = int(r[2]) if r[2] is not None else 0
        year = int(r[3]) if r[3] is not None else 0
        month = float(r[4]) if r[4] is not None else 0.0
        singer_score = float(r[5]) if r[5] is not None else np.nan
        lyrics = float(r[6]) if r[6] is not None else np.nan
        melody = float(r[7]) if r[7] is not None else np.nan
        memory = float(r[8]) if r[8] is not None else np.nan
        feeling = float(r[9]) if r[9] is not None else np.nan
        label = str(r[10]).strip() if r[10] is not None else ""
        orig_score = float(r[11]) if r[11] is not None else np.nan
        rel_score = float(r[12]) if r[12] is not None else 0.0
        country = str(r[16]).strip() if len(r) > 16 and r[16] else ""
        language = str(r[17]).strip() if len(r) > 17 and r[17] else ""
        genre = str(r[18]).strip() if len(r) > 18 and r[18] else ""
        
        row_dict = {
            "singer": singer, "song": song, "month_number": m_num,
            "year": year, "month": month, "singer_score": singer_score,
            "lyrics": lyrics, "melody": melody, "memory": memory,
            "feeling": feeling, "label": label, "original_score": orig_score,
            "relative_score": rel_score, "country": country,
            "language": language, "genre": genre
        }
        raw_song_data.append(row_dict)
        
        # Duo Expansion for singer analysis: credit both individual singers
        if singer in duo_map:
            for member in duo_map[singer]:
                member_row = dict(row_dict)
                member_row["singer"] = member
                expanded_singer_data.append(member_row)
        else:
            expanded_singer_data.append(row_dict)
            
    df_songs = pd.DataFrame(raw_song_data)
    df_singers = pd.DataFrame(expanded_singer_data)
    return df_songs, df_singers, duo_map


# --------------------------------------------------------------------------
# 1. Arbitrary Period Historical Song Rankings
# --------------------------------------------------------------------------
def compute_period_song_rankings(df_songs, start_month=1, end_month=None):
    """
    Compute song rankings across ANY arbitrary month range [start_month, end_month].
    Includes ALL songs that appeared in this period (even single appearances).
    """
    if end_month is None:
        end_month = df_songs["month_number"].max()
        
    sub = df_songs[(df_songs["month_number"] >= start_month) & 
                   (df_songs["month_number"] <= end_month) & 
                   (df_songs["song"] != "")].copy()
    
    if sub.empty:
        return pd.DataFrame(columns=[
            "period_rank", "singer", "song", "total_relative_score", "appearance_count",
            "avg_relative_score", "max_relative_score", "first_month_in_period",
            "last_month_in_period", "first_year", "last_year", "language", "country", "genre"
        ])
        
    grouped = sub.groupby(["singer", "song"]).agg(
        total_relative_score=("relative_score", "sum"),
        appearance_count=("relative_score", "count"),
        avg_relative_score=("relative_score", "mean"),
        max_relative_score=("relative_score", "max"),
        first_month_in_period=("month_number", "min"),
        last_month_in_period=("month_number", "max"),
        first_year=("year", "min"),
        last_year=("year", "max"),
        language=("language", "first"),
        country=("country", "first"),
        genre=("genre", "first")
    ).reset_index()
    
    grouped["total_relative_score"] = grouped["total_relative_score"].round(2)
    grouped["avg_relative_score"] = grouped["avg_relative_score"].round(2)
    grouped["max_relative_score"] = grouped["max_relative_score"].round(2)
    
    # Competition Rank: total_relative_score DESC, then count DESC, then max DESC
    grouped = grouped.sort_values(
        by=["total_relative_score", "appearance_count", "max_relative_score"],
        ascending=[False, False, False]
    ).reset_index(drop=True)
    
    grouped["period_rank"] = grouped["total_relative_score"].rank(ascending=False, method="min").astype(int)
    
    cols = [
        "period_rank", "singer", "song", "total_relative_score", "appearance_count",
        "avg_relative_score", "max_relative_score", "first_month_in_period",
        "last_month_in_period", "first_year", "last_year", "language", "country", "genre"
    ]
    return grouped[cols]


# --------------------------------------------------------------------------
# 2. Genius Shock Detection (Relative Score Based)
# --------------------------------------------------------------------------
def compute_genius_shock_detection(df_songs, window=12):
    """
    Genius Shock Detection using Relative Score:
    S_bar_t: monthly mean relative score.
    mu_12(t), sigma_12(t): 12-month rolling baseline mean and standard deviation.
    Z_shock(t) = (S_bar_t - mu_12(t)) / sigma_12(t).
    Two-tailed p-value = 2 * (1 - Phi(|Z_shock|)).
    Trigger condition: Z_shock > 1.96 or Z_shock < -1.96 (|Z_shock| > 1.96).
    """
    monthly = df_songs[df_songs["relative_score"].notnull()].groupby("month_number").agg(
        year=("year", "first"),
        month=("month", "first"),
        song_count=("song", "count"),
        avg_relative_score=("relative_score", "mean")
    ).reset_index().sort_values("month_number")
    
    # 12-month rolling baseline
    monthly["rolling_mu_12"] = monthly["avg_relative_score"].rolling(window=window, min_periods=3).mean()
    monthly["rolling_sigma_12"] = monthly["avg_relative_score"].rolling(window=window, min_periods=3).std(ddof=1)
    monthly["rolling_sigma_12"] = monthly["rolling_sigma_12"].replace(0, np.nan).fillna(1.0)
    
    monthly["z_shock"] = (monthly["avg_relative_score"] - monthly["rolling_mu_12"]) / monthly["rolling_sigma_12"]
    monthly["p_value"] = 2.0 * (1.0 - stats.norm.cdf(np.abs(monthly["z_shock"])))
    monthly["is_genius_shock"] = np.abs(monthly["z_shock"]) > 1.96
    
    def label_shock(z):
        if z > 1.96: return "Positive Shock (神作爆發)"
        elif z < -1.96: return "Negative Shock (低谷收斂)"
        return "Normal (常態波動)"
        
    monthly["shock_type"] = monthly["z_shock"].apply(label_shock)
    monthly["avg_relative_score"] = monthly["avg_relative_score"].round(2)
    monthly["rolling_mu_12"] = monthly["rolling_mu_12"].round(2)
    monthly["rolling_sigma_12"] = monthly["rolling_sigma_12"].round(3)
    monthly["z_shock"] = monthly["z_shock"].round(4)
    monthly["p_value"] = monthly["p_value"].round(5)
    return monthly


# --------------------------------------------------------------------------
# 3. Hierarchical Latent Consistency Diagnostics (CI / CV for Song and Singer)
# --------------------------------------------------------------------------
def compute_song_ci_diagnostics(df_songs):
    """
    Song CI / CV:
    For a song with N appearances (m = 1..N):
    Consolidated Song Component Vector: x_bar_i = (1/N) * sum_{m=1}^N x_{m, i} for i in 1..5
    Weighted Song Mean: mu_song = sum_{i=1}^5 w_i * x_bar_i
    Unbiased Weighted Variance: sigma_song^2 = sum_{i=1}^5 w_i * (x_bar_i - mu_song)^2 / 0.745
    CV_song = sigma_song / mu_song, CI_song = 1 - CV_song
    Includes ALL songs (even N=1) and computes CI Percentile.
    """
    valid = df_songs[df_songs[["singer_score", "lyrics", "melody", "memory", "feeling"]].notnull().all(axis=1)].copy()
    song_records = []
    for (s_name, song_name), grp in valid.groupby(["singer", "song"]):
        N = len(grp)
        x_bar = np.array([
            grp["singer_score"].mean(), grp["lyrics"].mean(),
            grp["melody"].mean(), grp["memory"].mean(), grp["feeling"].mean()
        ], dtype=float)
        mu_song = float(np.dot(x_bar, WEIGHTS))
        var_song = float(np.dot((x_bar - mu_song) ** 2, WEIGHTS) / DENOM_UNBIASED)
        sigma_song = math.sqrt(max(var_song, 0.0))
        cv_song = sigma_song / mu_song if mu_song > 0 else 0.0
        ci_song = 1.0 - cv_song
        song_records.append({
            "singer": s_name, "song": song_name, "appearances": N,
            "x_bar_singer": round(x_bar[0], 2), "x_bar_lyrics": round(x_bar[1], 2),
            "x_bar_melody": round(x_bar[2], 2), "x_bar_memory": round(x_bar[3], 2),
            "x_bar_feeling": round(x_bar[4], 2), "mu_song": round(mu_song, 2),
            "sigma_song": round(sigma_song, 3), "cv_song": round(cv_song, 4),
            "ci_song": round(ci_song, 4), "total_relative_score": round(grp["relative_score"].sum(), 2),
            "language": grp["language"].iloc[0], "country": grp["country"].iloc[0], "genre": grp["genre"].iloc[0]
        })
    df_song_ci = pd.DataFrame(song_records)
    df_song_ci["ci_percentile"] = (df_song_ci["ci_song"].rank(pct=True) * 100).round(2)
    return df_song_ci.sort_values(by=["ci_song", "appearances"], ascending=[False, False]).reset_index(drop=True)


def compute_singer_ci_diagnostics(df_singers):
    """
    Singer CI / CV with DUO EXPANSION & 2-STAGE HIERARCHICAL AGGREGATION:
    Stage 1: Song-Level Consolidated Average:
      bar_x_{j, i}^(song) = (1 / N_j) * sum_{m=1}^{N_j} x_{j, m, i}
    Stage 2: Singer-Level Equal-Weighted Component Mean:
      bar_x_i^(singer) = (1 / M) * sum_{j=1}^M bar_x_{j, i}^(song)
    Stage 3: Weighted Mean, Unbiased Variance, & Consistency Index:
      mu_singer = sum_{i=1}^5 w_i * bar_x_i^(singer)
      sigma_singer^2 = sum_{i=1}^5 w_i * (bar_x_i^(singer) - mu_singer)^2 / 0.745
      CV_singer = sigma_singer / mu_singer, CI_singer = 1 - CV_singer
    Includes ALL individual singers (even M=1) and computes CI Percentile.
    """
    valid = df_singers[df_singers[["singer_score", "lyrics", "melody", "memory", "feeling"]].notnull().all(axis=1)].copy()
    
    # Stage 1: Song-level consolidated average across appearances
    song_level = valid.groupby(["singer", "song"]).agg(
        x_singer=("singer_score", "mean"),
        x_lyrics=("lyrics", "mean"),
        x_melody=("melody", "mean"),
        x_memory=("memory", "mean"),
        x_feeling=("feeling", "mean"),
        orig_peak=("original_score", "max"),
        orig_floor=("original_score", "min"),
        rel_total=("relative_score", "sum"),
        appearances=("relative_score", "count")
    ).reset_index()
    
    # Stage 2 & 3: Singer-level equal-weighted component mean across M unique songs
    singer_records = []
    for s_name, grp in song_level.groupby("singer"):
        M = len(grp)
        # Equal average across all M unique songs
        x_bar_singer = np.array([
            grp["x_singer"].mean(),
            grp["x_lyrics"].mean(),
            grp["x_melody"].mean(),
            grp["x_memory"].mean(),
            grp["x_feeling"].mean()
        ], dtype=float)
        
        mu_singer = float(np.dot(x_bar_singer, WEIGHTS))
        var_singer = float(np.dot((x_bar_singer - mu_singer) ** 2, WEIGHTS) / DENOM_UNBIASED)
        sigma_singer = math.sqrt(max(var_singer, 0.0))
        cv_singer = sigma_singer / mu_singer if mu_singer > 0 else 0.0
        ci_singer = 1.0 - cv_singer
        
        peak_score = float(grp["orig_peak"].max())
        floor_score = float(grp["orig_floor"].min())
        total_app = int(grp["appearances"].sum())
        
        singer_records.append({
            "singer": s_name,
            "unique_songs": M,
            "total_appearances": total_app,
            "x_bar_singer": round(x_bar_singer[0], 2),
            "x_bar_lyrics": round(x_bar_singer[1], 2),
            "x_bar_melody": round(x_bar_singer[2], 2),
            "x_bar_memory": round(x_bar_singer[3], 2),
            "x_bar_feeling": round(x_bar_singer[4], 2),
            "peak_score": round(peak_score, 2),
            "floor_score": round(floor_score, 2),
            "mu_singer": round(mu_singer, 2),
            "sigma_singer": round(sigma_singer, 3),
            "cv_singer": round(cv_singer, 4),
            "ci_singer": round(ci_singer, 4),
            "total_relative_score": round(grp["rel_total"].sum(), 2)
        })
        
    df_singer_ci = pd.DataFrame(singer_records)
    df_singer_ci["ci_percentile"] = (df_singer_ci["ci_singer"].rank(pct=True) * 100).round(2)
    return df_singer_ci.sort_values(by=["ci_singer", "unique_songs"], ascending=[False, False]).reset_index(drop=True)


# --------------------------------------------------------------------------
# 4. Kaplan-Meier Survival Analysis & Unified 10D Survival Engine
# --------------------------------------------------------------------------
def segment_song_lifecycle_episodes(df_songs, song_ci_map, max_month=173):
    """
    Partition each song's history into discrete episodes m = 1, 2, ...
    Separated by gaps Delta t_gap > 12 months.
    Within episode m: T_m = t_last - t_first + 1.
    delta_m = 1 if inactive for > 12 months (or retired); delta_m = 0 if active within <= 12 months of study end.
    
    Unified 10-Dimensional Episode Vector v_m^(10D):
    [x_bar_singer, x_bar_lyrics, x_bar_melody, x_bar_memory, x_bar_feeling,
     S_peak, S_floor, mu_song, CI_song, is_revival] in R^10.
    """
    episodes = []
    for (s_name, song_name), grp in df_songs.groupby(["singer", "song"]):
        m_nums = sorted(grp["month_number"].unique())
        ep_groups = [[m_nums[0]]]
        for i in range(1, len(m_nums)):
            if m_nums[i] - m_nums[i-1] > 12:
                ep_groups.append([m_nums[i]])
            else:
                ep_groups[-1].append(m_nums[i])
                
        for m_idx, ep in enumerate(ep_groups, 1):
            t_first = ep[0]
            t_last = ep[-1]
            T_m = t_last - t_first + 1
            is_last_ep = (m_idx == len(ep_groups))
            delta = 1 if not is_last_ep else (1 if t_last <= (max_month - 12) else 0)
            
            ep_sub = grp[grp["month_number"].isin(ep)]
            x_bar = np.array([
                ep_sub["singer_score"].mean(),
                ep_sub["lyrics"].mean(),
                ep_sub["melody"].mean(),
                ep_sub["memory"].mean(),
                ep_sub["feeling"].mean()
            ], dtype=float)
            
            s_peak = float(ep_sub["original_score"].max())
            s_floor = float(ep_sub["original_score"].min())
            mu_song = float(np.dot(x_bar, WEIGHTS))
            var_song = float(np.dot((x_bar - mu_song) ** 2, WEIGHTS) / DENOM_UNBIASED)
            sigma_song = math.sqrt(max(var_song, 0.0))
            cv_song = sigma_song / mu_song if mu_song > 0 else 0.0
            ci_song = 1.0 - cv_song
            
            episodes.append({
                "singer": s_name,
                "song": song_name,
                "episode_m": m_idx,
                "is_revival": 1 if m_idx >= 2 else 0,
                "t_first": t_first,
                "t_last": t_last,
                "duration_T": T_m,
                "delta": delta,
                "x_singer": x_bar[0],
                "x_lyrics": x_bar[1],
                "x_melody": x_bar[2],
                "x_memory": x_bar[3],
                "x_feeling": x_bar[4],
                "s_peak": s_peak,
                "s_floor": s_floor,
                "mu_song": mu_song,
                "ci_song": ci_song
            })
            
    df_ep = pd.DataFrame(episodes)
    feat_cols = [
        "x_singer", "x_lyrics", "x_melody", "x_memory", "x_feeling",
        "s_peak", "s_floor", "mu_song", "ci_song", "is_revival"
    ]
    df_ep[feat_cols] = df_ep[feat_cols].fillna(df_ep[feat_cols].median())
    return df_ep, feat_cols


def build_kaplan_meier_baseline(df_ep, max_tau=173):
    """Baseline Kaplan-Meier curve across all episodes."""
    durations = np.sort(df_ep["duration_T"].unique())
    km_table_rows = []
    cum_s = 1.0
    greenwood_accum = 0.0
    
    for t in range(1, int(durations.max()) + 1):
        n_i = len(df_ep[df_ep["duration_T"] >= t])
        d_i = len(df_ep[(df_ep["duration_T"] == t) & (df_ep["delta"] == 1)])
        c_i = len(df_ep[(df_ep["duration_T"] == t) & (df_ep["delta"] == 0)])
        if n_i == 0:
            continue
        p_i = 1.0 - (d_i / n_i)
        cum_s *= p_i
        if n_i > d_i and n_i > 0 and d_i > 0:
            greenwood_accum += d_i / (n_i * (n_i - d_i))
        var_s = (cum_s ** 2) * greenwood_accum
        se_s = math.sqrt(max(var_s, 0.0))
        km_table_rows.append({
            "duration_months": int(t), "at_risk_n_i": int(n_i),
            "events_d_i": int(d_i), "censored_c_i": int(c_i),
            "conditional_p_i": round(p_i, 5), "survival_s_hat": round(cum_s, 5),
            "greenwood_var": round(var_s, 7), "greenwood_se": round(se_s, 5),
            "ci_95_lower": round(max(0.0, cum_s - 1.96 * se_s), 5),
            "ci_95_upper": round(min(1.0, cum_s + 1.96 * se_s), 5)
        })
    return pd.DataFrame(km_table_rows)


def compute_base_km(df_ep_all, max_tau=173):
    """Compute empirical baseline Kaplan-Meier curve S_base(t) and risk set step data across all historical episodes."""
    durs = df_ep_all["duration_T"].values
    dels = df_ep_all["delta"].values
    max_d = int(durs.max()) if len(durs) > 0 else 0
    s_dict = {0: 1.0}
    cum_s = 1.0
    steps = []
    for t in range(1, max_tau + 1):
        if t <= max_d:
            n_i = int(np.sum(durs >= t))
            d_i = int(np.sum((durs == t) & (dels == 1)))
        else:
            n_i = 0
            d_i = 0
        if n_i > 0:
            p_i = 1.0 - (d_i / n_i)
            cum_s *= p_i
            steps.append((t, n_i, d_i))
        s_dict[t] = cum_s
    return s_dict, steps


def fit_cox_ph_10d(X_mat, durations, deltas, l2_reg=10.0):
    """Fit 10D Cox Proportional Hazards coefficients beta_hat via Breslow partial likelihood."""
    unique_times = np.sort(np.unique(durations[deltas == 1]))
    risk_masks = [durations >= t for t in unique_times]
    event_masks = [(durations == t) & (deltas == 1) for t in unique_times]
    event_counts = [int(np.sum(em)) for em in event_masks]

    def neg_partial_ll(beta):
        eta = np.clip(X_mat @ beta, -20.0, 20.0)
        exp_eta = np.exp(eta)
        ll = 0.0
        for r_mask, e_mask, d_t in zip(risk_masks, event_masks, event_counts):
            ll += np.sum(eta[e_mask]) - d_t * np.log(np.sum(exp_eta[r_mask]))
        return -(ll - 0.5 * l2_reg * np.sum(beta ** 2))

    res = minimize(neg_partial_ll, np.zeros(X_mat.shape[1]), method="BFGS")
    return res.x


def eval_case_1_cox_conditional(t0, z0_10d, beta_hat, s_base, base_steps, k_horizons=[1, 12, 36], max_tau=173):
    """
    Branch A (Case 1, t0 >= 1): 10D Cox PH Conditional Survival & Conditional Expected Total Lifespan.
    Relative hazard multiplier: psi(z0) = exp(beta_hat^T z0).
    S_Cox(t0 + k | T > t0, z0) = [S_base(t0 + k) / S_base(t0)] ^ psi(z0).
    Conditional Delta-Method Variance & 95% Confidence Interval.
    Conditional Expected Total Lifespan: T_total(t0 | z0) = t0 + sum_{t=t0}^{tau-1} [S_base(t) / S_base(t0)] ^ psi(z0).
    """
    psi = float(np.exp(np.dot(beta_hat, z0_10d)))
    s_t0 = s_base.get(t0, s_base[max_tau])
    res = {"psi": round(psi, 4)}

    for k in k_horizons:
        target_t = t0 + k
        s_target = s_base.get(target_t, s_base[max_tau])
        if s_t0 <= 0:
            res[k] = {"s_cond": 0.0, "se": 0.0, "ci_lower": 0.0, "ci_upper": 0.0}
            continue
        s_cond = (s_target / s_t0) ** psi
        var_sum = sum(
            (psi ** 2) * (d_i / (n_i * (n_i - d_i)))
            for t_i, n_i, d_i in base_steps
            if t0 < t_i <= target_t and n_i > d_i and d_i > 0
        )
        se_cond = math.sqrt(max((s_cond ** 2) * var_sum, 0.0))
        res[k] = {
            "s_cond": round(s_cond, 4),
            "se": round(se_cond, 4),
            "ci_lower": round(max(0.0, s_cond - 1.96 * se_cond), 4),
            "ci_upper": round(min(1.0, s_cond + 1.96 * se_cond), 4)
        }

    if s_t0 > 0:
        rem_life = sum((s_base.get(t, 0.0) / s_t0) ** psi for t in range(t0, max_tau))
        res["lifespan"] = round(t0 + rem_life, 2)
    else:
        res["lifespan"] = float(t0)
    return res


def compute_global_smoothed_hazard(df_ep, max_tau=173):
    """
    Compute global smoothed monthly hazard h_global(t) using Jeffreys Beta(0.5, 0.5) prior:
    h_global(t) = (d_g(t) + 0.5) / (n_g(t) + 1.0) if n_g(t) > 0 else 0.65.
    """
    h_global = {}
    n_global = {}
    for t in range(1, max_tau + 1):
        n_g = int(len(df_ep[df_ep["duration_T"] >= t]))
        d_g = int(len(df_ep[(df_ep["duration_T"] == t) & (df_ep["delta"] == 1)]))
        n_global[t] = n_g
        h_global[t] = (d_g + 0.5) / (n_g + 1.0) if n_g > 0 else 0.65
    return h_global, n_global


def build_episode_score_lookup(df_songs):
    """Map (singer, song, episode_m, age_u) -> relative_score for local k-NN monthly score curve."""
    ep_lookup = {}
    for (s_name, song_name), grp in df_songs.groupby(["singer", "song"]):
        m_nums = sorted(grp["month_number"].unique())
        ep_groups = [[m_nums[0]]]
        for i in range(1, len(m_nums)):
            if m_nums[i] - m_nums[i - 1] > 12:
                ep_groups.append([m_nums[i]])
            else:
                ep_groups[-1].append(m_nums[i])
        for m_idx, ep in enumerate(ep_groups, 1):
            t_first = ep[0]
            sub = grp[grp["month_number"].isin(ep)]
            for _, row in sub.iterrows():
                u = int(row["month_number"]) - t_first
                ep_lookup[(s_name, song_name, m_idx, u)] = float(row["relative_score"])
    return ep_lookup


def eval_unified_eb_knn_survival(
    target_features, t0, df_ep, feat_cols, scaler, knn,
    h_global, n_global,
    ep_lookup=None, r_mean_self=0.0,
    exclude_indices=None, k_neighbors=50, lam=0.03, h_tail_floor=0.65,
    k_horizons=[1, 3, 6], max_tau=34
):
    """
    Unified Empirical-Bayes Smoothed Local 10D k-NN Survival Engine (Branch A & Branch B):
    - Branch B (t0 = 0): Unconditional survival S_local(k)
    - Branch A (t0 >= 1): Conditional survival S_local(t0 + k) / S_local(t0)
    - Uses Beta-prior shrinkage toward h_global(t) (lam=0.03) when local risk set n_w(t) > 0,
      and Exponential Tail Decay max(h_tail_floor, h_global(t)) when n_w(t) == 0.
    - Computes expected future relative score via survival-weighted k-NN age-specific score curve.
    - Weighted Greenwood Delta-Method Variance with Kish effective sample size.
    """
    target_z = scaler.transform([target_features])[0]
    dists, indices = knn.kneighbors([target_z])
    dists, indices = dists[0], indices[0]

    if exclude_indices is not None:
        mask = ~np.isin(indices, list(exclude_indices))
        dists = dists[mask][:k_neighbors]
        indices = indices[mask][:k_neighbors]
    else:
        dists = dists[:k_neighbors]
        indices = indices[:k_neighbors]

    w = 1.0 / (dists + 0.05)
    w /= np.sum(w)

    sub_nbrs = df_ep.iloc[indices]
    durations = sub_nbrs["duration_T"].values
    deltas = sub_nbrs["delta"].values

    tau_eval = max(max_tau, t0 + max(k_horizons) + 1)
    s_hat = {0: 1.0}
    cum_s = 1.0
    step_var_terms = {}

    for t_i in range(1, tau_eval + 1):
        mask_r = (durations >= t_i)
        n_wi = float(np.sum(w[mask_r]))
        mask_d = (durations == t_i) & (deltas == 1)
        d_wi = float(np.sum(w[mask_d]))

        if n_wi > 0:
            h_tilde = (d_wi + lam * h_global.get(t_i, 0.65)) / (n_wi + lam)
            h_tilde = min(max(h_tilde, 0.0), 0.99)
            sum_w_sq = float(np.sum(w[mask_r] ** 2))
            var_term = (h_tilde / (1.0 - h_tilde)) * (sum_w_sq / ((n_wi + lam) ** 2))
        else:
            h_tilde = max(h_tail_floor, h_global.get(t_i, 0.65))
            h_tilde = min(max(h_tilde, 0.0), 0.99)
            n_tail = max(n_global.get(t_i, 0), k_neighbors)
            var_term = (h_tilde / (1.0 - h_tilde)) * (1.0 / n_tail)

        cum_s *= (1.0 - h_tilde)
        s_hat[t_i] = cum_s
        step_var_terms[t_i] = var_term

    s_t0 = s_hat.get(t0, 0.0)
    rem_life = sum(s_hat[t] / s_t0 for t in range(t0 + 1, tau_eval + 1)) if s_t0 > 0 else 0.0
    total_lifespan = t0 + rem_life

    # Expected future relative score via survival-weighted k-NN monthly score profile
    exp_future_rel = 0.0
    if s_t0 > 0 and ep_lookup is not None:
        nbr_singers = sub_nbrs["singer"].values
        nbr_songs = sub_nbrs["song"].values
        nbr_eps = sub_nbrs["episode_m"].values
        for t_i in range(t0 + 1, tau_eval + 1):
            p_surv = s_hat[t_i] / s_t0
            mask_active = durations >= (t_i + 1)
            w_act = float(np.sum(w[mask_active]))
            if w_act > 0:
                weighted_score_sum = 0.0
                for idx_pos, is_act in enumerate(mask_active):
                    if is_act:
                        sc = ep_lookup.get((nbr_singers[idx_pos], nbr_songs[idx_pos], int(nbr_eps[idx_pos]), t_i), 0.0)
                        weighted_score_sum += w[idx_pos] * sc
                exp_r_u = weighted_score_sum / w_act
            else:
                exp_r_u = r_mean_self * 0.80
            exp_future_rel += p_surv * exp_r_u

    results = {
        "rem_life": round(rem_life, 2),
        "lifespan": round(total_lifespan, 2),
        "exp_future_rel": round(exp_future_rel, 2)
    }

    for k in k_horizons:
        target_t = t0 + k
        if s_t0 > 0:
            s_cond = min(max(s_hat[target_t] / s_t0, 0.0), 1.0)
            var_sum = sum(step_var_terms[u] for u in range(t0 + 1, target_t + 1))
            var_cond = (s_cond ** 2) * var_sum
            se_cond = math.sqrt(max(var_cond, 0.0))
        else:
            s_cond, se_cond = 0.0, 0.0

        results[k] = {
            "s_cond": round(s_cond, 4),
            "se": round(se_cond, 4),
            "ci_lower": round(max(0.0, s_cond - 1.96 * se_cond), 4),
            "ci_upper": round(min(1.0, s_cond + 1.96 * se_cond), 4)
        }
    return results


def forecast_songs_2026_10(
    df_songs, df_ep, feat_cols, scaler, knn,
    h_global, n_global,
    target_month=173
):
    """
    Unified Empirical-Bayes Smoothed Local 10D k-NN Survival & Relative Score Forecast for all songs in 2026/10 (Month 173):
    - Branch A (Case 1, t_elapsed >= 1): Conditional survival S_local(t0 + k) / S_local(t0)
    - Branch B (Cases 2, 3 & 4, t_elapsed == 0): Unconditional survival S_local(k)
    Horizons: Next month (2026/11, k=1), 3 months (2027/01, k=3), 6 months (2027/04, k=6).
    Also computes expected total cumulative relative score and expected all-time historical rank.
    """
    ep_lookup = build_episode_score_lookup(df_songs[df_songs["month_number"] <= target_month])
    all_time_scores = (
        df_songs[df_songs["month_number"] <= target_month]
        .groupby(["singer", "song"])["relative_score"]
        .sum()
        .to_dict()
    )
    songs_2026_10 = df_songs[df_songs["month_number"] == target_month][["singer", "song"]].drop_duplicates()

    forecast_rows = []
    for _, r in songs_2026_10.iterrows():
        s_name, song_name = r["singer"], r["song"]
        sub = df_ep[(df_ep["singer"] == s_name) & (df_ep["song"] == song_name)]
        if sub.empty:
            continue
        curr_ep = sub.iloc[-1]

        t_first = int(curr_ep["t_first"])
        t_elapsed = target_month - t_first
        feat_10d = [curr_ep[c] for c in feat_cols]
        self_indices = sub.index.tolist()

        obs_curr_ep_rows = df_songs[
            (df_songs["singer"] == s_name)
            & (df_songs["song"] == song_name)
            & (df_songs["month_number"] >= t_first)
            & (df_songs["month_number"] <= target_month)
        ]
        r_mean_self = float(obs_curr_ep_rows["relative_score"].mean()) if not obs_curr_ep_rows.empty else 0.0
        r_obs_all_time = float(all_time_scores.get((s_name, song_name), 0.0))

        if t_elapsed == 0:
            case_label = "Branch B: Cases 2, 3 & 4 (Fresh Start / Comeback, t0=0)"
        else:
            case_label = "Branch A: Case 1 (Ongoing Active Run, t0>=1)"

        preds = eval_unified_eb_knn_survival(
            feat_10d, t0=t_elapsed, df_ep=df_ep, feat_cols=feat_cols,
            scaler=scaler, knn=knn, h_global=h_global, n_global=n_global,
            ep_lookup=ep_lookup, r_mean_self=r_mean_self,
            exclude_indices=self_indices, k_neighbors=50, lam=0.03,
            h_tail_floor=0.65, k_horizons=[1, 3, 6], max_tau=34
        )

        exp_future_rel = preds["exp_future_rel"]
        exp_total_rel = round(r_obs_all_time + exp_future_rel, 2)

        forecast_rows.append({
            "singer": s_name,
            "song": song_name,
            "routing_case": case_label,
            "episode_m": int(curr_ep["episode_m"]),
            "is_revival": "Revival (復出)" if curr_ep["is_revival"] == 1 else "Debut (首度在榜)",
            "episode_start_month": t_first,
            "elapsed_months_t0": int(t_elapsed),
            "ci_song": round(curr_ep["ci_song"], 4),
            "p_survive_1m": round(preds[1]["s_cond"], 4),
            "p_survive_next_month_2026_11": round(preds[1]["s_cond"], 4),
            "ci_95_next_month": f"[{preds[1]['ci_lower']:.4f}, {preds[1]['ci_upper']:.4f}]",
            "p_survive_3m": round(preds[3]["s_cond"], 4),
            "p_survive_3months_2027_01": round(preds[3]["s_cond"], 4),
            "ci_95_3months": f"[{preds[3]['ci_lower']:.4f}, {preds[3]['ci_upper']:.4f}]",
            "p_survive_6m": round(preds[6]["s_cond"], 4),
            "p_survive_6months_2027_04": round(preds[6]["s_cond"], 4),
            "ci_95_6months": f"[{preds[6]['ci_lower']:.4f}, {preds[6]['ci_upper']:.4f}]",
            "expected_residual_life": preds["rem_life"],
            "cond_expected_total_lifespan": preds["lifespan"],
            "observed_rel_score": round(r_obs_all_time, 2),
            "expected_future_rel_score": exp_future_rel,
            "expected_total_rel_score": exp_total_rel
        })

    # Simultaneously update all 53 active songs in the historical pool before ranking
    updated_pool = dict(all_time_scores)
    for row in forecast_rows:
        updated_pool[(row["singer"], row["song"])] = row["expected_total_rel_score"]

    s_pool = pd.Series(updated_pool)
    pool_ranks = s_pool.rank(method="min", ascending=False).astype(int).to_dict()
    for row in forecast_rows:
        row["expected_historical_rank"] = pool_ranks[(row["singer"], row["song"])]

    df_forecast = pd.DataFrame(forecast_rows)
    return df_forecast.sort_values(
        by=["elapsed_months_t0", "cond_expected_total_lifespan"],
        ascending=[False, False]
    ).reset_index(drop=True)


# --------------------------------------------------------------------------
# 5. Multi-Component K-Means & KNN Singer Categorization (Duo Expanded)
# --------------------------------------------------------------------------
def compute_singer_clusters_and_knn(df_singer_ci, k_clusters=4, knn_neighbors=5):
    """
    9D Feature Vector for all individual singers (Duos expanded via Stage 1->2->3):
    v = [x_bar_singer, x_bar_lyrics, x_bar_melody, x_bar_memory, x_bar_feeling,
         peak_score, floor_score, mu_singer, ci_singer]
    Standardized via Z-score scaling -> K-Means Archetypes -> KNN peer inference.
    """
    feature_cols = [
        "x_bar_singer", "x_bar_lyrics", "x_bar_melody", "x_bar_memory", "x_bar_feeling",
        "peak_score", "floor_score", "mu_singer", "ci_singer"
    ]
    df_feat = df_singer_ci.copy()
    X = df_feat[feature_cols].values
    scaler = StandardScaler()
    X_scaled = scaler.fit_transform(X)
    
    kmeans = KMeans(n_clusters=k_clusters, random_state=42, n_init=10)
    df_feat["cluster_id"] = kmeans.fit_predict(X_scaled)
    
    cluster_profiles = {}
    for c in range(k_clusters):
        sub_c = df_feat[df_feat["cluster_id"] == c]
        cluster_profiles[c] = {
            "count": len(sub_c),
            "mean_mu": sub_c["mu_singer"].mean(),
            "mean_ci": sub_c["ci_singer"].mean(),
            "mean_feeling": sub_c["x_bar_feeling"].mean()
        }
    sorted_c = sorted(cluster_profiles.keys(), key=lambda c: cluster_profiles[c]["mean_mu"], reverse=True)
    archetype_names = {
        sorted_c[0]: "Balanced Core Legends (全方位殿堂級)",
        sorted_c[1]: "Melodic/Vocal Virtuosos (旋律/美聲實力派)",
        sorted_c[2]: "Lyrical/Nostalgia Specialists (敘事/情感氛圍派)",
        sorted_c[3]: "Emerging / High-Variance Hitmakers (新興/潛力爆發型)"
    }
    df_feat["archetype"] = df_feat["cluster_id"].map(archetype_names)
    
    knn = NearestNeighbors(n_neighbors=min(knn_neighbors + 1, len(df_feat)), metric="euclidean")
    knn.fit(X_scaled)
    distances, indices = knn.kneighbors(X_scaled)
    
    peers, dists, peer_archs = [], [], []
    for i in range(len(df_feat)):
        p_idx = indices[i][1] if len(indices[i]) > 1 else indices[i][0]
        peers.append(df_feat.iloc[p_idx]["singer"])
        dists.append(round(float(distances[i][1] if len(distances[i]) > 1 else 0.0), 3))
        peer_archs.append(df_feat.iloc[p_idx]["archetype"])
        
    df_feat["nearest_peer_veteran"] = peers
    df_feat["peer_euclidean_distance"] = dists
    df_feat["peer_archetype"] = peer_archs
    return df_feat, kmeans, scaler, cluster_profiles, archetype_names


# --------------------------------------------------------------------------
# Excel Export Engine (11 Distinct Sheets)
# --------------------------------------------------------------------------
def export_advanced_analytics_workbook(
    p1_df, p2_df, p3_df, p4_df, p5_df,
    shock_df, song_ci_df, singer_ci_df,
    km_df, forecast_2026_df, singer_clusters_df,
    filename="advanced_song_analytics.xlsx"
):
    """Save all analytical outputs into an 11-sheet formatted Excel workbook."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # Remove default sheet
    
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
    alert_fill = PatternFill(start_color="FFEBEE", end_color="FFEBEE", fill_type="solid")
    border_thin = Border(
        left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9')
    )
    
    def write_sheet(ws, title, df_data, highlight_col=None, highlight_val=None):
        ws.title = title
        ws.views.sheetView[0].showGridLines = True
        headers = list(df_data.columns)
        for col_idx, h in enumerate(headers, 1):
            cell = ws.cell(1, col_idx, h)
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border_thin
            
        for row_idx, row in enumerate(df_data.itertuples(index=False), 2):
            is_zebra = (row_idx % 2 == 0)
            is_highlight = False
            if highlight_col and highlight_col in headers:
                if row[headers.index(highlight_col)] == highlight_val:
                    is_highlight = True
                    
            for col_idx, val in enumerate(row, 1):
                cell = ws.cell(row_idx, col_idx, val)
                cell.border = border_thin
                cell.fill = alert_fill if is_highlight else (zebra_fill if is_zebra else PatternFill(fill_type=None))
                if isinstance(val, (int, np.integer)):
                    cell.alignment = Alignment(horizontal="right")
                    cell.number_format = '#,##0'
                elif isinstance(val, (float, np.floating)):
                    cell.alignment = Alignment(horizontal="right")
                    if headers[col_idx - 1] == "greenwood_var":
                        cell.number_format = '0.000000'
                    else:
                        cell.number_format = '#,##0.00'
                elif isinstance(val, bool):
                    cell.alignment = Alignment(horizontal="center")
                else:
                    cell.alignment = Alignment(horizontal="left")
                    
        for c in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in c)
            col_letter = get_column_letter(c[0].column)
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 32)
            
    print("  - Writing 5 Arbitrary Period Ranking sheets...")
    write_sheet(wb.create_sheet("區間1_2011.11-2015.8"), "區間1_2011.11-2015.8", p1_df)
    write_sheet(wb.create_sheet("區間2_2015.9-2020.8"), "區間2_2015.9-2020.8", p2_df)
    write_sheet(wb.create_sheet("區間3_2018.2-2021.3"), "區間3_2018.2-2021.3", p3_df)
    write_sheet(wb.create_sheet("區間4_2020.9-2023.5"), "區間4_2020.9-2023.5", p4_df)
    write_sheet(wb.create_sheet("區間5_2023.6-2026.3"), "區間5_2023.6-2026.3", p5_df)
    
    print("  - Writing Genius Shock Detection...")
    write_sheet(wb.create_sheet("天才震撼(Genius_Shock)"), "天才震撼(Genius_Shock)", shock_df, highlight_col="is_genius_shock", highlight_val=True)
    
    print("  - Writing Song CI Diagnostics...")
    write_sheet(wb.create_sheet("歌曲診斷(CI_song)"), "歌曲診斷(CI_song)", song_ci_df)
    
    print("  - Writing Singer CI Diagnostics (Duo Expanded & 2-Stage Hierarchical)...")
    write_sheet(wb.create_sheet("歌手診斷(CI_singer)"), "歌手診斷(CI_singer)", singer_ci_df)
    
    print("  - Writing Kaplan-Meier Baseline Survival...")
    write_sheet(wb.create_sheet("歌曲生存分析(KM)"), "歌曲生存分析(KM)", km_df)
    
    print("  - Writing 2026/10 Song Survival Forecast (Unified Local k-NN)...")
    write_sheet(wb.create_sheet("2026年10月歌曲生存預測"), "2026年10月歌曲生存預測", forecast_2026_df)
    
    print("  - Writing Singer K-Means & KNN Categorization...")
    write_sheet(wb.create_sheet("歌手分群與KNN"), "歌手分群與KNN", singer_clusters_df)
    
    wb.save(filename)
    print(f"[OK] Successfully saved all 11 sheets to {filename}")


# --------------------------------------------------------------------------
# Main Execution Pipeline
# --------------------------------------------------------------------------
def main(target_month=None, step_score_file="musik original grade calculation.xlsx", duo_file="duo list(dimension).xlsx", out_excel="advanced_song_analytics.xlsx"):
    print("====================================================================")
    print("Executing Fully Unified Advanced Song Analytics Engine...")
    print("====================================================================")
    
    # 0. Load Data
    df_songs, df_singers, duo_map = load_data(step_score_file, duo_file)
    formal_ms = df_songs[(df_songs["month"] >= 1) & (df_songs["month"] <= 12) & (df_songs["month"] % 1 == 0)]["month_number"]
    if target_month is None:
        target_month = int(formal_ms.max()) if not formal_ms.empty else int(df_songs["month_number"].max())
    print(f"[Data Loaded] Total song rows: {len(df_songs):,}, Expanded singer rows: {len(df_singers):,}, Duos mapped: {len(duo_map)}, Target Month: {target_month}")
    
    # 1. Five Core Arbitrary Period Rankings (ALL songs included)
    print("\n--- 1. Computing 5 Benchmark Arbitrary Period Rankings (All Songs) ---")
    p1 = compute_period_song_rankings(df_songs, start_month=1, end_month=39)     # 2011/11 - 2015/8
    p2 = compute_period_song_rankings(df_songs, start_month=40, end_month=99)   # 2015/9 - 2020/8
    p3 = compute_period_song_rankings(df_songs, start_month=69, end_month=106)  # 2018/2 - 2021/3
    p4 = compute_period_song_rankings(df_songs, start_month=100, end_month=132) # 2020/9 - 2023/5
    p5 = compute_period_song_rankings(df_songs, start_month=133, end_month=max(166, target_month))
    
    print(f"  P1 (2011/11-2015/8): {len(p1)} songs | Top: #{p1.iloc[0]['period_rank']} {p1.iloc[0]['singer']} - {p1.iloc[0]['song']} ({p1.iloc[0]['total_relative_score']})")
    print(f"  P2 (2015/9-2020/8):   {len(p2)} songs | Top: #{p2.iloc[0]['period_rank']} {p2.iloc[0]['singer']} - {p2.iloc[0]['song']} ({p2.iloc[0]['total_relative_score']})")
    print(f"  P3 (2018/2-2021/3):   {len(p3)} songs | Top: #{p3.iloc[0]['period_rank']} {p3.iloc[0]['singer']} - {p3.iloc[0]['song']} ({p3.iloc[0]['total_relative_score']})")
    print(f"  P4 (2020/9-2023/5):   {len(p4)} songs | Top: #{p4.iloc[0]['period_rank']} {p4.iloc[0]['singer']} - {p4.iloc[0]['song']} ({p4.iloc[0]['total_relative_score']})")
    print(f"  P5 (2023/6-latest):   {len(p5)} songs | Top: #{p5.iloc[0]['period_rank']} {p5.iloc[0]['singer']} - {p5.iloc[0]['song']} ({p5.iloc[0]['total_relative_score']})")
    
    # 2. Genius Shock Detection (Relative Score Based, Z_shock & p-value only)
    print("\n--- 2. Computing Genius Shock Detection (Relative Score Based) ---")
    shock_df = compute_genius_shock_detection(df_songs, window=12)
    shocks = shock_df[shock_df["is_genius_shock"]]
    print(f"Genius Shock Events (|Z_shock| > 1.96): {len(shocks)} months out of {len(shock_df)} total months:")
    for s in shocks.itertuples():
        print(f"  Month {s.month_number} ({int(s.year)}/{int(s.month):02d}) -> Avg Rel: {s.avg_relative_score:.2f}, Baseline: {s.rolling_mu_12:.2f} ± {s.rolling_sigma_12:.3f}, Z_shock: {s.z_shock:.2f}, p: {s.p_value:.4f} ({s.shock_type})")
        
    # 3. Hierarchical Latent Consistency Diagnostics (CI / CV for Song and Singer)
    print("\n--- 3. Computing Song CI & 2-Stage Hierarchical Singer CI ---")
    song_ci_df = compute_song_ci_diagnostics(df_songs)
    singer_ci_df = compute_singer_ci_diagnostics(df_singers)
    print(f"Total songs diagnosed: {len(song_ci_df):,}")
    print(f"Total individual singers diagnosed (duos expanded, equal song weight): {len(singer_ci_df):,}")
    
    print("\nTop 5 Most Consistent Established Artists (>= 10 songs, Duo Expanded):")
    for a in singer_ci_df[singer_ci_df["unique_songs"] >= 10].head(5).itertuples():
        print(f"  {a.singer} | M={a.unique_songs} songs | CI: {a.ci_singer:.4f} (PR {a.ci_percentile:.1f}%) | Mu: {a.mu_singer:.2f} | Peak: {a.peak_score}")
        
    # 4. Kaplan-Meier Survival Analysis & Unified 10D Survival Engine
    print("\n--- 4. Computing Kaplan-Meier Episodes & Unified 10D Survival Predictions ---")
    song_ci_map = dict(zip(zip(song_ci_df["singer"], song_ci_df["song"]), song_ci_df["ci_song"]))
    df_ep, feat_cols = segment_song_lifecycle_episodes(df_songs, song_ci_map, max_month=target_month)
    km_df = build_kaplan_meier_baseline(df_ep, max_tau=target_month)
    
    # 10D Standardization
    scaler = StandardScaler()
    X_ep_10d = scaler.fit_transform(df_ep[feat_cols].values)
    durations = df_ep["duration_T"].values
    deltas = df_ep["delta"].values
    
    # Fit 10D Cox Proportional Hazards Model
    print("  - Fitting 10D Cox Proportional Hazards Model (L2 Regularized Breslow Likelihood)...")
    beta_hat = fit_cox_ph_10d(X_ep_10d, durations, deltas, l2_reg=10.0)
    print(f"  - Cox coefficients beta_hat estimated: {np.round(beta_hat, 4)}")
    
    # Global smoothed hazard for Empirical-Bayes Local k-NN Survival
    h_global, n_global = compute_global_smoothed_hazard(df_ep, max_tau=target_month)
    
    # Fit 10D KNN model with buffer (+20) for Leave-One-Out filtering
    knn_model = NearestNeighbors(n_neighbors=min(70, len(df_ep)), metric="euclidean")
    knn_model.fit(X_ep_10d)
    
    forecast_2026_df = forecast_songs_2026_10(
        df_songs, df_ep, feat_cols, scaler, knn_model,
        h_global, n_global,
        target_month=target_month
    )
    print(f"Forecasts computed for all {len(forecast_2026_df)} songs appearing in Month {target_month}:")
    for f in forecast_2026_df.head(5).itertuples():
        print(f"  {f.singer} - {f.song} | Case: {f.routing_case} | Elapsed t0: {f.elapsed_months_t0}m | 1M: {f.p_survive_1m:.1%} {f.ci_95_next_month} | 3M: {f.p_survive_3m:.1%} | 6M: {f.p_survive_6m:.1%} | Total Lifespan: {f.cond_expected_total_lifespan}m")
        
    # 5. Multi-Component K-Means Archetypes & KNN (Duo Expanded & 2-Stage Features)
    print("\n--- 5. Computing Multi-Component K-Means & KNN (Duo Expanded) ---")
    singer_clusters_df, kmeans, scaler_s, profiles, archetypes = compute_singer_clusters_and_knn(singer_ci_df, k_clusters=4, knn_neighbors=5)
    for c_id, arch_name in archetypes.items():
        p = profiles[c_id]
        print(f"  {arch_name}: {p['count']} individual artists | Avg Score: {p['mean_mu']:.2f} | Avg CI: {p['mean_ci']:.4f}")
        
    # Export to Excel (11 Tabs)
    export_advanced_analytics_workbook(
        p1, p2, p3, p4, p5,
        shock_df, song_ci_df, singer_ci_df,
        km_df, forecast_2026_df, singer_clusters_df,
        filename=out_excel
    )
    print(f"\n[SUCCESS] All 11 sheets successfully exported to {out_excel}")


if __name__ == "__main__":
    main()
