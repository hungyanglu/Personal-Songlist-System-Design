-- ==========================================================================
-- Historical Singer Ranking View (歷史歌手排名 - historical_singer_ranking.sql)
-- Pure CREATE VIEW implementation (no CREATE TABLE) derived from dimension tables
-- and dbo.[v_step_score_table] / dbo.[v_historical_song_ranking].
-- Implements 4 time horizons:
--   1: 歷史        (month_number >= 1)
--   2: 2015年9月後 (month_number >= 40)
--   3: 2020年9月後 (month_number >= 100)
--   4: 2023年6月後 (month_number >= 133)
-- Rules:
--   - Expands ALL duos via dbo.[duo_list] cleanly to every member singer
--     (appearances, rewards, >12mo weighted relative scores, career dates, spread, Top-100 count).
--   - Includes nomination-only entries from dbo.[award_list] (where award IS NULL)
--     mapped to month = 14.0 for [次數] and [最近獲獎].
--   - Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

IF OBJECT_ID(N'dbo.[v_historical_singer_ranking]', N'V') IS NOT NULL
    DROP VIEW dbo.[v_historical_singer_ranking];
GO

CREATE VIEW dbo.[v_historical_singer_ranking] AS
WITH duo_members AS (
    SELECT DISTINCT [duo], [name]
    FROM dbo.[duo_list]
),
step_base AS (
    SELECT
        s.[row_id],
        s.[singer] AS [raw_singer],
        s.[song],
        s.[month_number],
        s.[year],
        s.[month],
        s.[relative_score],
        s.[reward],
        CASE WHEN s.[song] IS NOT NULL AND LTRIM(RTRIM(s.[song])) <> N'' THEN 1 ELSE 0 END AS [has_song],
        CASE WHEN s.[month] <= 12.0 AND s.[month] = FLOOR(s.[month]) THEN 1 ELSE 0 END AS [is_formal_month],
        CASE
            WHEN s.[month] <= 12.0 AND s.[month] = FLOOR(s.[month])
            THEN s.[year] * 12 + CAST(s.[month] AS INT)
            ELSE NULL
        END AS [cal_ym],
        CAST(s.[year] AS DECIMAL(10, 1)) * 100.0 + s.[month] AS [ym_code]
    FROM dbo.[v_step_score_table] s
),
horizon_step AS (
    SELECT
        h.[horizon_id],
        h.[horizon_name],
        r.[row_id],
        r.[raw_singer],
        r.[song],
        r.[month_number],
        r.[relative_score],
        r.[reward],
        r.[has_song],
        r.[is_formal_month],
        r.[cal_ym],
        r.[ym_code],
        CASE WHEN r.[month_number] >= h.[min_mn] THEN 1 ELSE 0 END AS [in_h],
        CASE
            WHEN r.[month_number] >= h.[min_mn] AND r.[is_formal_month] = 1 AND r.[has_song] = 1
            THEN 1
            ELSE 0
        END AS [in_h_formal_song]
    FROM step_base r
    CROSS JOIN (VALUES
        (1, N'歷史', 1.0),
        (2, N'2015年9月後', 40.0),
        (3, N'2020年9月後', 100.0),
        (4, N'2023年6月後', 133.0)
    ) AS h([horizon_id], [horizon_name], [min_mn])
),
song_lags AS (
    SELECT
        hs.*,
        LAG(hs.[cal_ym]) OVER (
            PARTITION BY hs.[horizon_id], hs.[in_h_formal_song], hs.[raw_singer], hs.[song]
            ORDER BY hs.[month_number], hs.[row_id]
        ) AS [prev_cal_ym]
    FROM horizon_step hs
),
song_flags AS (
    SELECT
        sl.*,
        CASE
            WHEN sl.[in_h_formal_song] = 1 AND sl.[prev_cal_ym] IS NOT NULL AND (sl.[cal_ym] - sl.[prev_cal_ym]) > 12
            THEN 1
            ELSE 0
        END AS [is_over_12]
    FROM song_lags sl
),
song_mult AS (
    SELECT
        sf.*,
        CASE
            WHEN sf.[in_h_formal_song] = 1 THEN
                1 + SUM(sf.[is_over_12]) OVER (
                    PARTITION BY sf.[horizon_id], sf.[in_h_formal_song], sf.[raw_singer], sf.[song]
                    ORDER BY sf.[month_number], sf.[row_id]
                    ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
                )
            ELSE 1
        END AS [multiplier]
    FROM song_flags sf
),
expanded_events AS (
    SELECT
        sm.[horizon_id],
        sm.[horizon_name],
        COALESCE(dm.[name], sm.[raw_singer]) AS [singer],
        sm.[month_number],
        sm.[ym_code],
        sm.[in_h],
        CASE WHEN sm.[in_h] = 1 AND sm.[is_formal_month] = 1 THEN 1 ELSE 0 END AS [in_h_formal],
        0 AS [is_award_nom],
        sm.[reward],
        sm.[relative_score] * sm.[multiplier] AS [weighted_relative_score]
    FROM song_mult sm
    LEFT JOIN duo_members dm
        ON sm.[raw_singer] = dm.[duo]

    UNION ALL

    SELECT
        h.[horizon_id],
        h.[horizon_name],
        a.[name] AS [singer],
        m.[number] AS [month_number],
        CAST(a.[year] AS DECIMAL(10, 1)) * 100.0 + 14.0 AS [ym_code],
        CASE WHEN m.[number] >= h.[min_mn] THEN 1 ELSE 0 END AS [in_h],
        0 AS [in_h_formal],
        1 AS [is_award_nom],
        0.0 AS [reward],
        0.0 AS [weighted_relative_score]
    FROM dbo.[award_list] a
    INNER JOIN dbo.[month_number] m
        ON m.[year] = a.[year] AND m.[month] = 14.0
    CROSS JOIN (VALUES
        (1, N'歷史', 1.0),
        (2, N'2015年9月後', 40.0),
        (3, N'2020年9月後', 100.0),
        (4, N'2023年6月後', 133.0)
    ) AS h([horizon_id], [horizon_name], [min_mn])
    WHERE a.[award] IS NULL
),
singer_core AS (
    SELECT
        ee.[horizon_id],
        ee.[horizon_name],
        ee.[singer],
        SUM(ee.[in_h]) AS [次數],
        ROUND(SUM(CASE WHEN ee.[in_h] = 1 THEN ee.[reward] ELSE 0.0 END), 2) AS [獎懲],
        ROUND(SUM(CASE WHEN ee.[in_h] = 1 THEN ee.[weighted_relative_score] ELSE 0.0 END), 2) AS [積分],
        MAX(ee.[ym_code]) AS [latest_ym_code],
        MIN(CASE WHEN ee.[is_award_nom] = 0 THEN ee.[ym_code] END) AS [first_ym_code]
    FROM expanded_events ee
    GROUP BY ee.[horizon_id], ee.[horizon_name], ee.[singer]
),
formal_month_counts AS (
    SELECT
        ee.[horizon_id],
        ee.[singer],
        ee.[month_number],
        COUNT(*) AS [ak]
    FROM expanded_events ee
    WHERE ee.[in_h_formal] = 1
    GROUP BY ee.[horizon_id], ee.[singer], ee.[month_number]
),
formal_month_lags AS (
    SELECT
        fmc.*,
        LAG(fmc.[month_number]) OVER (
            PARTITION BY fmc.[horizon_id], fmc.[singer]
            ORDER BY fmc.[month_number]
        ) AS [prev_mn]
    FROM formal_month_counts fmc
),
formal_month_starts AS (
    SELECT
        fml.*,
        CASE WHEN fml.[prev_mn] IS NULL OR (fml.[month_number] - fml.[prev_mn]) > 5.0 THEN 1 ELSE 0 END AS [is_start]
    FROM formal_month_lags fml
),
formal_month_running AS (
    SELECT
        fms.*,
        SUM(fms.[is_start]) OVER (
            PARTITION BY fms.[horizon_id], fms.[singer]
            ORDER BY fms.[month_number]
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
        ) AS [ao]
    FROM formal_month_starts fms
),
singer_spread AS (
    SELECT
        fmr.[horizon_id],
        fmr.[singer],
        COUNT(*) AS [出現月份],
        SUM(fmr.[is_start]) AS [開頭],
        CASE WHEN COUNT(*) > 0 THEN SUM(fmr.[ao] + fmr.[ak]) - 1 ELSE 0 END AS [傳唱]
    FROM formal_month_running fmr
    GROUP BY fmr.[horizon_id], fmr.[singer]
),
singer_top100 AS (
    SELECT
        sr.[horizon_id],
        COALESCE(dm.[name], sr.[歌手]) AS [singer],
        COUNT(*) AS [百大歌曲數]
    FROM dbo.[v_historical_song_ranking] sr
    LEFT JOIN duo_members dm
        ON sr.[歌手] = dm.[duo]
    WHERE sr.[is_top100] = 1
    GROUP BY sr.[horizon_id], COALESCE(dm.[name], sr.[歌手])
),
combined AS (
    SELECT
        sc.[horizon_id],
        sc.[horizon_name] AS [時間範圍],
        sl.[singer] AS [歌手],
        TRIM(sl.[country]) AS [國家],
        sl.[language] AS [語言],
        COALESCE(sc.[次數], 0) AS [次數],
        COALESCE(sc.[獎懲], 0.0) AS [獎懲],
        ROUND(
            COALESCE(sc.[次數], 0) * 0.3
            + COALESCE(sc.[獎懲], 0.0) * 0.7
            + COALESCE(sp.[傳唱], 0),
            2
        ) AS [影響力],
        COALESCE(sc.[積分], 0.0) AS [積分],
        CAST(FLOOR(sc.[latest_ym_code] / 100.0) AS INT) AS [最近獲獎年],
        CAST(sc.[latest_ym_code] - FLOOR(sc.[latest_ym_code] / 100.0) * 100.0 AS DECIMAL(10, 1)) AS [最近獲獎月],
        CAST(FLOOR(sc.[first_ym_code] / 100.0) AS INT) AS [首次入選年],
        CAST(sc.[first_ym_code] - FLOOR(sc.[first_ym_code] / 100.0) * 100.0 AS DECIMAL(10, 1)) AS [首次入選月],
        COALESCE(sp.[出現月份], 0) AS [出現月份],
        COALESCE(sp.[開頭], 0) AS [開頭],
        COALESCE(sp.[傳唱], 0) AS [傳唱],
        COALESCE(t100.[百大歌曲數], 0) AS [百大歌曲數]
    FROM dbo.[singer_list] sl
    INNER JOIN singer_core sc
        ON sc.[singer] = sl.[singer]
    LEFT JOIN singer_spread sp
        ON sp.[horizon_id] = sc.[horizon_id] AND sp.[singer] = sl.[singer]
    LEFT JOIN singer_top100 t100
        ON t100.[horizon_id] = sc.[horizon_id] AND t100.[singer] = sl.[singer]
),
ranked AS (
    SELECT
        c.*,
        RANK() OVER (
            PARTITION BY c.[horizon_id]
            ORDER BY
                c.[影響力] DESC,
                c.[獎懲] DESC,
                c.[傳唱] DESC,
                c.[次數] DESC,
                c.[最近獲獎年] DESC,
                c.[最近獲獎月] DESC,
                c.[首次入選年] DESC,
                c.[首次入選月] DESC,
                c.[積分] DESC
        ) AS [名次],
        RANK() OVER (
            PARTITION BY c.[horizon_id]
            ORDER BY
                c.[獎懲] DESC,
                c.[次數] DESC,
                c.[最近獲獎年] DESC,
                c.[最近獲獎月] DESC,
                c.[首次入選年] DESC,
                c.[首次入選月] DESC,
                c.[積分] DESC
        ) AS [積分排名]
    FROM combined c
)
SELECT
    r.[horizon_id],
    r.[時間範圍],
    r.[名次],
    RANK() OVER (
        PARTITION BY r.[horizon_id]
        ORDER BY r.[傳唱] DESC, r.[名次] ASC
    ) AS [傳唱排名],
    r.[積分排名],
    r.[歌手],
    r.[國家],
    r.[語言],
    r.[次數],
    r.[獎懲],
    r.[影響力],
    r.[積分],
    r.[最近獲獎年],
    r.[最近獲獎月],
    r.[首次入選年],
    r.[首次入選月],
    RANK() OVER (
        PARTITION BY r.[horizon_id], r.[語言]
        ORDER BY r.[名次] ASC
    ) AS [語言排名],
    r.[出現月份],
    r.[開頭],
    r.[傳唱],
    r.[百大歌曲數]
FROM ranked r;
GO
