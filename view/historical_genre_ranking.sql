-- ==========================================================================
-- Historical Genre Ranking View (歷史風格排名 - historical_genre_ranking.sql)
-- Pure CREATE VIEW implementation (no CREATE TABLE) derived from dimension tables,
-- dbo.[v_step_score_table], and dbo.[v_historical_song_ranking].
-- Implements 4 time horizons:
--   1: 歷史        (month_number >= 1)
--   2: 2015年9月後 (month_number >= 40)
--   3: 2020年9月後 (month_number >= 100)
--   4: 2023年6月後 (month_number >= 133)
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

IF OBJECT_ID(N'dbo.[v_historical_genre_ranking]', N'V') IS NOT NULL
    DROP VIEW dbo.[v_historical_genre_ranking];
GO

CREATE VIEW dbo.[v_historical_genre_ranking] AS
WITH duo_members AS (
    SELECT DISTINCT [duo], [name]
    FROM dbo.[duo_list]
),
step_base AS (
    SELECT
        s.[row_id],
        s.[singer],
        s.[song],
        s.[month_number],
        s.[relative_score],
        s.[reward],
        CONCAT(s.[language], N'-', s.[gerne]) AS [genre],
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
        r.*,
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
            PARTITION BY hs.[horizon_id], hs.[in_h_formal_song], hs.[singer], hs.[song]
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
                    PARTITION BY sf.[horizon_id], sf.[in_h_formal_song], sf.[singer], sf.[song]
                    ORDER BY sf.[month_number], sf.[row_id]
                    ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
                )
            ELSE 1
        END AS [multiplier]
    FROM song_flags sf
),
genre_scores AS (
    SELECT
        sm.[horizon_id],
        sm.[horizon_name] AS [時間範圍],
        sm.[genre] AS [類型],
        ROUND(SUM(CASE WHEN sm.[in_h] = 1 THEN sm.[reward] ELSE 0.0 END), 2) AS [積分],
        ROUND(SUM(CASE WHEN sm.[in_h] = 1 THEN sm.[relative_score] * sm.[multiplier] ELSE 0.0 END), 2) AS [總分],
        CAST(FLOOR(MAX(sm.[ym_code]) / 100.0) AS INT) AS [最近登場年],
        CAST(MAX(sm.[ym_code]) - FLOOR(MAX(sm.[ym_code]) / 100.0) * 100.0 AS DECIMAL(10, 1)) AS [最近登場月],
        CAST(FLOOR(MIN(sm.[ym_code]) / 100.0) AS INT) AS [初登場年],
        CAST(MIN(sm.[ym_code]) - FLOOR(MIN(sm.[ym_code]) / 100.0) * 100.0 AS DECIMAL(10, 1)) AS [初登場月]
    FROM song_mult sm
    GROUP BY sm.[horizon_id], sm.[horizon_name], sm.[genre]
),
singer_last_mn AS (
    SELECT
        COALESCE(dm.[name], s.[singer]) AS [member_singer],
        MAX(s.[month_number]) AS [last_mn]
    FROM dbo.[v_step_score_table] s
    LEFT JOIN duo_members dm
        ON s.[singer] = dm.[duo]
    GROUP BY COALESCE(dm.[name], s.[singer])
),
genre_singer_counts AS (
    SELECT
        h.[horizon_id],
        CONCAT(sl.[language], N'-', sl.[gerne]) AS [genre],
        COUNT(*) AS [歌手數]
    FROM dbo.[singer_list] sl
    INNER JOIN singer_last_mn slm
        ON slm.[member_singer] = sl.[singer]
    CROSS JOIN (VALUES (1, 1.0), (2, 40.0), (3, 100.0), (4, 133.0)) AS h([horizon_id], [min_mn])
    WHERE slm.[last_mn] >= h.[min_mn]
    GROUP BY h.[horizon_id], CONCAT(sl.[language], N'-', sl.[gerne])
),
genre_song_counts AS (
    SELECT
        sr.[horizon_id],
        sr.[風格] AS [genre],
        SUM(CASE WHEN sr.[總分] > 0.0 THEN 1 ELSE 0 END) AS [歌曲數],
        SUM(CASE WHEN sr.[is_top100] = 1 THEN 1 ELSE 0 END) AS [百大歌曲數]
    FROM dbo.[v_historical_song_ranking] sr
    GROUP BY sr.[horizon_id], sr.[風格]
),
merged AS (
    SELECT
        gs.[horizon_id],
        gs.[時間範圍],
        gs.[類型],
        gs.[積分],
        gs.[總分],
        COALESCE(gsc.[歌手數], 0) AS [歌手數],
        COALESCE(gso.[歌曲數], 0) AS [歌曲數],
        gs.[最近登場年],
        gs.[最近登場月],
        gs.[初登場年],
        gs.[初登場月],
        COALESCE(gso.[百大歌曲數], 0) AS [百大歌曲數]
    FROM genre_scores gs
    LEFT JOIN genre_singer_counts gsc
        ON gsc.[horizon_id] = gs.[horizon_id] AND gsc.[genre] = gs.[類型]
    LEFT JOIN genre_song_counts gso
        ON gso.[horizon_id] = gs.[horizon_id] AND gso.[genre] = gs.[類型]
),
with_influence AS (
    SELECT
        m.*,
        COALESCE(CAST(m.[歌曲數] AS FLOAT) / NULLIF(MAX(CAST(m.[歌曲數] AS FLOAT)) OVER (PARTITION BY m.[horizon_id]), 0.0), 0.0) * 40.0
        + COALESCE(CAST(m.[歌手數] AS FLOAT) / NULLIF(MAX(CAST(m.[歌手數] AS FLOAT)) OVER (PARTITION BY m.[horizon_id]), 0.0), 0.0) * 30.0
        + COALESCE(CAST(m.[積分] AS FLOAT) / NULLIF(MAX(CAST(m.[積分] AS FLOAT)) OVER (PARTITION BY m.[horizon_id]), 0.0), 0.0) * 20.0
        + COALESCE(CAST(m.[總分] AS FLOAT) / NULLIF(MAX(CAST(m.[總分] AS FLOAT)) OVER (PARTITION BY m.[horizon_id]), 0.0), 0.0) * 10.0 AS [影響力]
    FROM merged m
)
SELECT
    w.[horizon_id],
    w.[時間範圍],
    RANK() OVER (
        PARTITION BY w.[horizon_id]
        ORDER BY
            w.[影響力] DESC,
            w.[歌曲數] DESC,
            w.[歌手數] DESC,
            w.[積分] DESC,
            w.[總分] DESC,
            w.[最近登場年] DESC,
            w.[最近登場月] DESC,
            w.[初登場年] ASC,
            w.[初登場月] ASC
    ) AS [排名],
    w.[類型],
    w.[積分],
    w.[總分],
    w.[歌手數],
    w.[歌曲數],
    w.[影響力],
    w.[最近登場年],
    w.[最近登場月],
    w.[初登場年],
    w.[初登場月],
    w.[百大歌曲數]
FROM with_influence w;
GO
