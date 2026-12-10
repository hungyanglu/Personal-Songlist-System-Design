"""
====================================================================================================
Branch A-Gap: Dormant Active Song Survival & Return Analytics (gap_dormant_survival_analytics.py)
====================================================================================================
Evaluates songs that are NOT on the target month's chart (e.g., 2026/10, Month 173),
yet remain within the 12-month active window (1 <= gap g = target_month - t_last <= 12).

Mathematical Formulation (Branch A-Gap):
1. Gap-Conditioned Return Probability P_hat_return(g | z0):
   Empirical-Bayes shrinkage of the 50-NN weighted historical return rate after a g-month
   absence toward the global baseline p_global_return(g).
2. Immediate Next-Month Appearance Probability P_hat_imm(g | z0):
   P_hat_return(g | z0) * P_hat(appear at t_last + g + 1 | return within 12 months).
3. Gap-Conditioned Survival Probability S_hat_gap(t_obs + g + k | T >= t_obs, G = g):
   P_hat_return(g | z0) * [S_local(t_obs + g + k) / S_local(t_obs + g + 1)], for k >= 1.
4. Expected Residual Lifespan & Expected Future Relative Score:
   Scaled by P_hat_return(g | z0) because (1 - P_hat_return) represents songs that already
   retired at t_last with zero future lifespan and zero future score.
"""

import numpy as np
import pandas as pd
from sklearn.neighbors import NearestNeighbors
from sklearn.preprocessing import StandardScaler

import advanced_song_analytics as asa


def compute_gap_event_stats(df_songs, max_obs_month=161):
    """
    For every historical episode (singer, song, episode_m), tabulate for each gap g in 1..12:
      - A_j(g): number of times an absence of at least g consecutive months occurred (m <= max_obs_month - 12)
      - R_j(g): number of those absences that successfully returned within [m + g + 1, m + 12]
      - I_j(g): number of those absences that returned immediately at m + g + 1 (next month)
    """
    ep_gap_stats = {}
    global_totals = {g: [0, 0, 0] for g in range(1, 13)}  # [A, R, I]

    for (s_name, song_name), grp in df_songs.groupby(["singer", "song"]):
        ms = sorted(grp["month_number"].unique())
        ep_groups = [[ms[0]]]
        for i in range(1, len(ms)):
            if ms[i] - ms[i - 1] > 12:
                ep_groups.append([ms[i]])
            else:
                ep_groups[-1].append(ms[i])

        for m_idx, ep in enumerate(ep_groups, 1):
            ep_set = set(ep)
            stats_m = {}
            for g in range(1, 13):
                a_cnt, r_cnt, i_cnt = 0, 0, 0
                for m in ep:
                    if m > max_obs_month:
                        continue
                    # Check if consecutive months [m+1, ..., m+g] are all absent
                    if all((m + d) not in ep_set for d in range(1, g + 1)):
                        a_cnt += 1
                        if any((m + g + 1 <= mn <= m + 12) for mn in ep):
                            r_cnt += 1
                            if (m + g + 1) in ep_set:
                                i_cnt += 1
                stats_m[g] = (a_cnt, r_cnt, i_cnt)
                global_totals[g][0] += a_cnt
                global_totals[g][1] += r_cnt
                global_totals[g][2] += i_cnt
            ep_gap_stats[(s_name, song_name, m_idx)] = stats_m

    global_rates = {}
    for g, (tot_a, tot_r, tot_i) in global_totals.items():
        p_ret = tot_r / tot_a if tot_a > 0 else 0.0
        p_imm_given_ret = tot_i / tot_r if tot_r > 0 else 0.0
        global_rates[g] = {
            "total_absences": tot_a,
            "total_returns": tot_r,
            "total_immediate": tot_i,
            "p_global_return": p_ret,
            "p_global_imm_given_ret": p_imm_given_ret,
        }
    return ep_gap_stats, global_rates


def eval_branch_a_gap(
    target_features, t_obs, gap_g, df_ep, feat_cols, scaler, knn,
    h_global, ep_gap_stats, global_rates, ep_lookup, r_mean_self,
    exclude_indices=None, k_neighbors=50, lam=0.03, lam_gap=0.15,
    lam_imm=0.05, h_tail_floor=0.65, max_tau=40
):
    """
    Evaluate Branch A-Gap survival, immediate appearance, residual life, and future score
    for a dormant active song with observed duration t_obs and current inactivity gap_g (1 <= gap_g <= 12).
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

    # 1. Gap-Conditioned Return Probability & Immediate Next-Month Appearance Probability
    w_abs, w_ret, w_imm = 0.0, 0.0, 0.0
    nbr_singers = sub_nbrs["singer"].values
    nbr_songs = sub_nbrs["song"].values
    nbr_eps = sub_nbrs["episode_m"].values

    for idx_pos in range(len(sub_nbrs)):
        key = (nbr_singers[idx_pos], nbr_songs[idx_pos], int(nbr_eps[idx_pos]))
        na, nr, ni = ep_gap_stats.get(key, {}).get(gap_g, (0, 0, 0))
        w_abs += w[idx_pos] * na
        w_ret += w[idx_pos] * nr
        w_imm += w[idx_pos] * ni

    g_info = global_rates[gap_g]
    p_ret_local = (w_ret + lam_gap * g_info["p_global_return"]) / (w_abs + lam_gap)
    p_imm_given_ret = (w_imm + lam_imm * g_info["p_global_imm_given_ret"]) / (w_ret + lam_imm)
    p_imm_next = p_ret_local * p_imm_given_ret

    # 2. Local Empirical-Bayes Smoothed Survival Curve S_local(t)
    t_ret_start = t_obs + gap_g + 1
    tau_eval = max(max_tau, t_ret_start + 12)

    s_hat = {0: 1.0}
    cum_s = 1.0
    for t_i in range(1, tau_eval + 1):
        mask_r = (durations >= t_i)
        n_wi = float(np.sum(w[mask_r]))
        mask_d = (durations == t_i) & (deltas == 1)
        d_wi = float(np.sum(w[mask_d]))
        if n_wi > 0:
            h_tilde = (d_wi + lam * h_global.get(t_i, 0.65)) / (n_wi + lam)
        else:
            h_tilde = max(h_tail_floor, h_global.get(t_i, 0.65))
        h_tilde = min(max(h_tilde, 0.0), 0.99)
        cum_s *= (1.0 - h_tilde)
        s_hat[t_i] = cum_s

    s_base_ret = s_hat.get(t_ret_start, 0.0)
    if s_base_ret > 0:
        p_surv_k1 = p_ret_local
        p_surv_k3 = p_ret_local * (s_hat.get(t_obs + gap_g + 3, 0.0) / s_base_ret)
        p_surv_k6 = p_ret_local * (s_hat.get(t_obs + gap_g + 6, 0.0) / s_base_ret)

        rem_if_ret = float(gap_g + 1) + sum(
            s_hat[t] / s_base_ret for t in range(t_ret_start + 1, tau_eval + 1)
        )

        # Future relative score starting from next month (0-based age = t_obs + gap_g)
        fut_rel_if_ret = 0.0
        for t_i in range(t_ret_start, tau_eval + 1):
            p_cond_ret = 1.0 if t_i == t_ret_start else (s_hat[t_i] / s_base_ret)
            age_u = t_i - 1
            mask_act = durations >= (age_u + 1)
            w_act = float(np.sum(w[mask_act]))
            if w_act > 0:
                sc_sum = 0.0
                for idx_pos, is_a in enumerate(mask_act):
                    if is_a:
                        sc_sum += w[idx_pos] * ep_lookup.get(
                            (nbr_singers[idx_pos], nbr_songs[idx_pos], int(nbr_eps[idx_pos]), age_u),
                            0.0,
                        )
                exp_r_u = sc_sum / w_act
            else:
                exp_r_u = r_mean_self * 0.80
            fut_rel_if_ret += p_cond_ret * exp_r_u
    else:
        p_surv_k1 = p_ret_local
        p_surv_k3 = 0.0
        p_surv_k6 = 0.0
        rem_if_ret = float(gap_g + 1)
        fut_rel_if_ret = r_mean_self * 0.80

    exp_rem_life = p_ret_local * rem_if_ret
    exp_total_life = t_obs + exp_rem_life
    exp_fut_rel = p_ret_local * fut_rel_if_ret

    return {
        "p_surv_k1": round(p_surv_k1, 4),
        "p_imm_next": round(p_imm_next, 4),
        "p_surv_k3": round(p_surv_k3, 4),
        "p_surv_k6": round(p_surv_k6, 4),
        "exp_rem_life": round(exp_rem_life, 2),
        "exp_total_life": round(exp_total_life, 2),
        "exp_fut_rel": round(exp_fut_rel, 2),
    }


def forecast_dormant_active_songs(target_month=None, output_excel="gap_dormant_survival_2026_10.xlsx", step_score_file="musik original grade calculation.xlsx", duo_file="duo list(dimension).xlsx"):
    """
    Identify all dormant active songs at target_month (1 <= target_month - t_last <= 12)
    and compute Branch A-Gap predictions.
    """
    df_songs, _, _ = asa.load_data(step_score_file, duo_file)
    if target_month is None:
        formal_ms = df_songs[(df_songs["month"] >= 1) & (df_songs["month"] <= 12) & (df_songs["month"] % 1 == 0)]["month_number"]
        target_month = int(formal_ms.max()) if not formal_ms.empty else int(df_songs["month_number"].max())

    print("====================================================================")
    print(f"Branch A-Gap: Dormant Active Song Analytics (Target Month {target_month})")
    print("====================================================================")

    df_sub = df_songs[df_songs["month_number"] <= target_month].copy()

    song_ci_df = asa.compute_song_ci_diagnostics(df_sub)
    song_ci_map = dict(zip(zip(song_ci_df["singer"], song_ci_df["song"]), song_ci_df["ci_song"]))
    df_ep, feat_cols = asa.segment_song_lifecycle_episodes(df_sub, song_ci_map, max_month=target_month)

    ep_gap_stats, global_rates = compute_gap_event_stats(df_sub, max_obs_month=target_month - 12)
    ep_lookup = asa.build_episode_score_lookup(df_sub)
    h_global, _ = asa.compute_global_smoothed_hazard(df_ep, max_tau=target_month)

    all_time_scores = df_sub.groupby(["singer", "song"])["relative_score"].sum().to_dict()

    scaler = StandardScaler()
    X_ep = scaler.fit_transform(df_ep[feat_cols].values)
    knn = NearestNeighbors(n_neighbors=min(70, len(df_ep)), metric="euclidean").fit(X_ep)

    print(
        f"Global Gap=1 Return Rate: {global_rates[1]['p_global_return']:.2%} "
        f"({global_rates[1]['total_returns']}/{global_rates[1]['total_absences']}), "
        f"Immediate Return | Return: {global_rates[1]['p_global_imm_given_ret']:.2%}"
    )

    # Filter dormant active episodes: 1 <= target_month - t_last <= 12
    dormant_eps = df_ep[
        (df_ep["delta"] == 0)
        & (df_ep["t_last"] < target_month)
        & ((target_month - df_ep["t_last"]) <= 12)
    ].copy()

    forecast_rows = []
    for _, curr_ep in dormant_eps.iterrows():
        s_name = curr_ep["singer"]
        song_name = curr_ep["song"]
        t_first = int(curr_ep["t_first"])
        t_last = int(curr_ep["t_last"])
        t_obs = t_last - t_first + 1
        gap_g = target_month - t_last

        self_indices = df_ep[(df_ep["singer"] == s_name) & (df_ep["song"] == song_name)].index.tolist()
        feat_10d = [curr_ep[c] for c in feat_cols]

        obs_rows = df_sub[
            (df_sub["singer"] == s_name)
            & (df_sub["song"] == song_name)
            & (df_sub["month_number"] >= t_first)
        ]
        r_mean_self = float(obs_rows["relative_score"].mean()) if not obs_rows.empty else 0.0
        r_obs_all_time = float(all_time_scores.get((s_name, song_name), 0.0))

        res = eval_branch_a_gap(
            feat_10d, t_obs=t_obs, gap_g=gap_g, df_ep=df_ep, feat_cols=feat_cols,
            scaler=scaler, knn=knn, h_global=h_global, ep_gap_stats=ep_gap_stats,
            global_rates=global_rates, ep_lookup=ep_lookup, r_mean_self=r_mean_self,
            exclude_indices=self_indices, k_neighbors=50, lam=0.03, lam_gap=0.15,
            lam_imm=0.05, h_tail_floor=0.65, max_tau=40
        )

        forecast_rows.append({
            "singer": s_name,
            "song": song_name,
            "episode_m": int(curr_ep["episode_m"]),
            "t_first": t_first,
            "t_last": t_last,
            "observed_duration_t_obs": t_obs,
            "inactive_gap_months_g": gap_g,
            "p_survive_next_month_k1": res["p_surv_k1"],
            "p_immediate_appear_next_month": res["p_imm_next"],
            "p_appear_within_12m": res["p_surv_k1"],
            "p_survive_3months_k3": res["p_surv_k3"],
            "p_survive_6months_k6": res["p_surv_k6"],
            "expected_residual_life": res["exp_rem_life"],
            "expected_total_lifespan": res["exp_total_life"],
            "observed_rel_score": round(r_obs_all_time, 2),
            "expected_future_rel_score": res["exp_fut_rel"],
            "expected_total_rel_score": round(r_obs_all_time + res["exp_fut_rel"], 2),
        })

    df_out = pd.DataFrame(forecast_rows).sort_values(
        by=["inactive_gap_months_g", "p_survive_next_month_k1"],
        ascending=[True, False],
    ).reset_index(drop=True)

    df_out.to_excel(output_excel, index=False, sheet_name="休眠期活躍歌曲預測(Branch_A_Gap)")
    print(f"\nTotal dormant active songs (1 <= gap <= 12): {len(df_out)}")
    print("\n--- Top 10 Gap=1 Songs (2026/09 Active, 2026/10 Absent) ---")
    print(
        df_out[df_out["inactive_gap_months_g"] == 1]
        .head(10)[[
            "singer", "song", "observed_duration_t_obs",
            "p_survive_next_month_k1", "p_immediate_appear_next_month",
            "p_survive_3months_k3", "expected_total_lifespan", "expected_future_rel_score"
        ]]
        .to_string(index=False)
    )
    print(f"\n[OK] Saved full dormant forecast to {output_excel}")
    return df_out


if __name__ == "__main__":
    forecast_dormant_active_songs(target_month=None, output_excel="gap_dormant_survival_2026_10.xlsx")
