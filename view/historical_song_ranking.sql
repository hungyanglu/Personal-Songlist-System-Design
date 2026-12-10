-- ==========================================================================
-- Historical Song Ranking Views (歷史歌曲排名 - historical_song_ranking.sql)
-- Pure CREATE VIEW implementation (no CREATE TABLE) derived from dbo.[v_step_score_table].
-- Implements 4 time horizons:
--   1: 歷史        (month_number >= 1)
--   2: 2015年9月後 (month_number >= 40)
--   3: 2020年9月後 (month_number >= 100)
--   4: 2023年6月後 (month_number >= 133)
-- Multiplier Rule (>12 calendar months gap between consecutive formal monthly appearances):
--   - Within each horizon independently (resetting to 1x at first appearance in horizon):
--     Only formal monthly appearances (month <= 12 AND FLOOR(month) = month, i.e., label is blank or '月')
--     advance the calendar clock cal_ym = year * 12 + CAST(month AS INT) and can increment multiplier.
--     If (cal_ym - prev_cal_ym) > 12, multiplier increments by +1 cumulatively for this song in this horizon.
--   - Half-year/year-end award rows (month IN (6.5, 13, 14)) do NOT advance the clock and keep multiplier = 1.
--   - weighted_relative_score = relative_score * multiplier.
-- Architecture: Zero post-scan self-joins (single linear scan + window aggregation)
-- to avoid Nested-Loops cardinality misestimation over OPENJSON-backed views.
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

IF OBJECT_ID(N'dbo.[v_historical_song_horizon_detail]', N'V') IS NOT NULL
    DROP VIEW dbo.[v_historical_song_horizon_detail];
GO

CREATE VIEW dbo.[v_historical_song_horizon_detail] AS
WITH base_rows AS (
    SELECT
        s.[row_id],
        s.[singer],
        s.[song],
        s.[month_number],
        s.[year],
        s.[month],
        s.[label],
        s.[relative_score],
        s.[reward],
        TRIM(s.[country]) AS [country],
        s.[language],
        s.[gerne],
        CASE WHEN s.[month] <= 12.0 AND s.[month] = FLOOR(s.[month]) THEN 1 ELSE 0 END AS [is_formal_month],
        CASE
            WHEN s.[month] <= 12.0 AND s.[month] = FLOOR(s.[month])
            THEN s.[year] * 12 + CAST(s.[month] AS INT)
            ELSE NULL
        END AS [cal_ym]
    FROM dbo.[v_step_score_table] s
    WHERE s.[song] IS NOT NULL AND LTRIM(RTRIM(s.[song])) <> N''
),
horizon_expanded AS (
    SELECT
        h.[horizon_id],
        h.[horizon_name],
        r.[row_id],
        r.[singer],
        r.[song],
        r.[month_number],
        r.[year],
        r.[month],
        r.[label],
        r.[relative_score],
        r.[reward],
        r.[country],
        r.[language],
        r.[gerne],
        r.[is_formal_month],
        r.[cal_ym],
        LAG(r.[cal_ym]) OVER (
            PARTITION BY h.[horizon_id], r.[is_formal_month], r.[singer], r.[song]
            ORDER BY r.[month_number], r.[row_id]
        ) AS [prev_cal_ym],
        LAG(r.[month_number]) OVER (
            PARTITION BY h.[horizon_id], r.[is_formal_month], r.[singer], r.[song]
            ORDER BY r.[month_number], r.[row_id]
        ) AS [prev_mn]
    FROM base_rows r
    CROSS JOIN (VALUES
        (1, N'歷史', 1.0),
        (2, N'2015年9月後', 40.0),
        (3, N'2020年9月後', 100.0),
        (4, N'2023年6月後', 133.0)
    ) AS h([horizon_id], [horizon_name], [min_mn])
    WHERE r.[month_number] >= h.[min_mn]
),
with_flags AS (
    SELECT
        e.*,
        CASE
            WHEN e.[is_formal_month] = 1 AND e.[prev_cal_ym] IS NOT NULL AND (e.[cal_ym] - e.[prev_cal_ym]) > 12
            THEN 1
            ELSE 0
        END AS [is_over_12],
        CASE
            WHEN e.[is_formal_month] = 1 AND (e.[prev_mn] IS NULL OR (e.[month_number] - e.[prev_mn]) > 5.0)
            THEN 1
            ELSE 0
        END AS [is_start]
    FROM horizon_expanded e
),
with_running AS (
    SELECT
        w.*,
        CASE
            WHEN w.[is_formal_month] = 1 THEN
                1 + SUM(w.[is_over_12]) OVER (
                    PARTITION BY w.[horizon_id], w.[is_formal_month], w.[singer], w.[song]
                    ORDER BY w.[month_number], w.[row_id]
                    ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
                )
            ELSE 1
        END AS [multiplier],
        CASE
            WHEN w.[is_formal_month] = 1 THEN
                SUM(w.[is_start]) OVER (
                    PARTITION BY w.[horizon_id], w.[is_formal_month], w.[singer], w.[song]
                    ORDER BY w.[month_number], w.[row_id]
                    ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
                )
            ELSE 0
        END AS [spread_block]
    FROM with_flags w
)
SELECT
    [horizon_id],
    [horizon_name] AS [時間範圍],
    [row_id],
    [singer],
    [song],
    [month_number],
    [year],
    [month],
    [label],
    [relative_score],
    [multiplier],
    [relative_score] * [multiplier] AS [weighted_relative_score],
    [reward],
    [country],
    [language],
    [gerne],
    [is_formal_month],
    [is_over_12],
    [is_start],
    [spread_block]
FROM with_running;
GO

IF OBJECT_ID(N'dbo.[v_historical_song_ranking]', N'V') IS NOT NULL
    DROP VIEW dbo.[v_historical_song_ranking];
GO

CREATE VIEW dbo.[v_historical_song_ranking] AS
WITH base_rows AS (
    SELECT
        s.[row_id],
        s.[singer],
        s.[song],
        s.[month_number],
        s.[year],
        s.[month],
        s.[relative_score],
        TRIM(s.[country]) AS [country],
        s.[language],
        s.[gerne],
        CASE WHEN s.[month] <= 12.0 AND s.[month] = FLOOR(s.[month]) THEN 1 ELSE 0 END AS [is_formal_month],
        CASE
            WHEN s.[month] <= 12.0 AND s.[month] = FLOOR(s.[month])
            THEN s.[year] * 12 + CAST(s.[month] AS INT)
            ELSE NULL
        END AS [cal_ym],
        CAST(s.[year] AS DECIMAL(10, 1)) * 100.0 + s.[month] AS [ym_code]
    FROM dbo.[v_step_score_table] s
    WHERE s.[song] IS NOT NULL AND LTRIM(RTRIM(s.[song])) <> N''
),
horizon_expanded AS (
    SELECT
        h.[horizon_id],
        h.[horizon_name],
        h.[min_mn],
        r.[row_id],
        r.[singer],
        r.[song],
        r.[month_number],
        r.[relative_score],
        r.[country],
        r.[language],
        r.[gerne],
        r.[is_formal_month],
        r.[cal_ym],
        r.[ym_code],
        CASE WHEN r.[month_number] >= h.[min_mn] THEN 1 ELSE 0 END AS [in_h],
        CASE WHEN r.[month_number] >= h.[min_mn] AND r.[is_formal_month] = 1 THEN 1 ELSE 0 END AS [in_h_formal]
    FROM base_rows r
    CROSS JOIN (VALUES
        (1, N'歷史', 1.0),
        (2, N'2015年9月後', 40.0),
        (3, N'2020年9月後', 100.0),
        (4, N'2023年6月後', 133.0)
    ) AS h([horizon_id], [horizon_name], [min_mn])
),
with_lags AS (
    SELECT
        e.*,
        LAG(e.[cal_ym]) OVER (
            PARTITION BY e.[horizon_id], e.[in_h_formal], e.[singer], e.[song]
            ORDER BY e.[month_number], e.[row_id]
        ) AS [prev_cal_ym],
        LAG(e.[month_number]) OVER (
            PARTITION BY e.[horizon_id], e.[in_h_formal], e.[singer], e.[song]
            ORDER BY e.[month_number], e.[row_id]
        ) AS [prev_mn]
    FROM horizon_expanded e
),
with_flags AS (
    SELECT
        w.*,
        CASE
            WHEN w.[in_h_formal] = 1 AND w.[prev_cal_ym] IS NOT NULL AND (w.[cal_ym] - w.[prev_cal_ym]) > 12
            THEN 1
            ELSE 0
        END AS [is_over_12],
        CASE
            WHEN w.[in_h_formal] = 1 AND (w.[prev_mn] IS NULL OR (w.[month_number] - w.[prev_mn]) > 5.0)
            THEN 1
            ELSE 0
        END AS [is_start]
    FROM with_lags w
),
with_running AS (
    SELECT
        wf.*,
        CASE
            WHEN wf.[in_h_formal] = 1 THEN
                1 + SUM(wf.[is_over_12]) OVER (
                    PARTITION BY wf.[horizon_id], wf.[in_h_formal], wf.[singer], wf.[song]
                    ORDER BY wf.[month_number], wf.[row_id]
                    ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
                )
            ELSE 1
        END AS [multiplier],
        CASE
            WHEN wf.[in_h_formal] = 1 THEN
                SUM(wf.[is_start]) OVER (
                    PARTITION BY wf.[horizon_id], wf.[in_h_formal], wf.[singer], wf.[song]
                    ORDER BY wf.[month_number], wf.[row_id]
                    ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
                )
            ELSE 0
        END AS [spread_block]
    FROM with_flags wf
),
agg_by_horizon AS (
    SELECT
        wr.[horizon_id],
        wr.[horizon_name] AS [時間範圍],
        wr.[singer] AS [歌手],
        MAX(wr.[song] COLLATE Latin1_General_BIN2) COLLATE DATABASE_DEFAULT AS [歌曲],
        MAX(wr.[language]) AS [語言],
        CONCAT(MAX(wr.[language]), N'-', MAX(wr.[gerne])) AS [風格],
        MAX(wr.[country]) AS [國家],
        CAST(FLOOR(MIN(wr.[ym_code]) / 100.0) AS INT) AS [年分],
        CAST(MIN(wr.[ym_code]) - FLOOR(MIN(wr.[ym_code]) / 100.0) * 100.0 AS DECIMAL(10, 1)) AS [月份],
        CAST(FLOOR(MAX(wr.[ym_code]) / 100.0) AS INT) AS [最近年分],
        CAST(MAX(wr.[ym_code]) - FLOOR(MAX(wr.[ym_code]) / 100.0) * 100.0 AS DECIMAL(10, 1)) AS [最近月份],
        ROUND(SUM(CASE WHEN wr.[in_h] = 1 THEN wr.[relative_score] ELSE 0.0 END), 2) AS [累積積分],
        SUM(wr.[in_h_formal]) AS [次數(含最佳歌曲)],
        ROUND(SUM(CASE WHEN wr.[in_h] = 1 THEN wr.[relative_score] * wr.[multiplier] ELSE 0.0 END), 2) AS [總分],
        SUM(wr.[is_start]) AS [開頭次數],
        SUM(wr.[spread_block]) AS [傳唱]
    FROM with_running wr
    GROUP BY wr.[horizon_id], wr.[horizon_name], wr.[singer], wr.[song]
),
step_ranks AS (
    SELECT
        ag.*,
        RANK() OVER (
            PARTITION BY ag.[horizon_id]
            ORDER BY ag.[累積積分] DESC, ag.[年分] DESC, ag.[月份] DESC
        ) AS [積分排名],
        RANK() OVER (
            PARTITION BY ag.[horizon_id]
            ORDER BY ag.[傳唱] DESC, ag.[累積積分] DESC, ag.[年分] DESC, ag.[月份] DESC
        ) AS [傳唱排名]
    FROM agg_by_horizon ag
),
final_ranks AS (
    SELECT
        sr.*,
        RANK() OVER (
            PARTITION BY sr.[horizon_id]
            ORDER BY sr.[總分] DESC, sr.[積分排名] ASC
        ) AS [名次]
    FROM step_ranks sr
)
SELECT
    fr.[horizon_id],
    fr.[時間範圍],
    fr.[名次],
    fr.[歌手],
    fr.[歌曲],
    fr.[語言],
    fr.[風格],
    fr.[國家],
    fr.[年分],
    fr.[月份],
    fr.[最近年分],
    fr.[最近月份],
    fr.[累積積分],
    fr.[次數(含最佳歌曲)],
    fr.[積分排名],
    fr.[傳唱排名],
    RANK() OVER (
        PARTITION BY fr.[horizon_id], fr.[語言]
        ORDER BY fr.[名次] ASC
    ) AS [語言排名],
    fr.[總分],
    fr.[開頭次數],
    fr.[傳唱],
    CASE
        WHEN ROW_NUMBER() OVER (
            PARTITION BY fr.[horizon_id]
            ORDER BY fr.[名次] ASC, fr.[積分排名] ASC, fr.[歌手] ASC, fr.[歌曲] ASC
        ) <= 100 THEN 1
        ELSE 0
    END AS [is_top100]
FROM final_ranks fr;
GO
