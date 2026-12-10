-- ==========================================================================
-- 逐步積分表 (Step-by-Step Score Table View - step_score_table.sql)
-- Pure CREATE VIEW implementation reading precomputed Python results from:
--   - sequential_horizon_normalization(intermediate).sql:
--       * dbo.[monthly_homo_window] (173 rows)
--       * dbo.[step_score_python_normalization] (4,270 rows; 15 * Percentile)
--   - dbo.[v_monthly_homo_window]: exposes monthly homogeneous windows from intermediate table.
--   - dbo.[v_step_score_table]: reproduces exact columns & logic of [逐步積分表]
--     in [musik original grade calculation.xlsx].
--   - Deduplicates dbo.[duo_list] by [duo] so duo songs are not multiplied.
--   - Exact match to dbo.[month_number] using DECIMAL(10,1) ([month] & [number]).
--   - Uses active monthly [singer_score] from dbo.[v_singer_score_active_events]
--     when unlabeled; when [label] is present, [singer_score] and [original_score] are NULL.
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

-- Drop legacy step_score_table table if present from earlier table-based scripts
IF OBJECT_ID(N'dbo.[step_score_table]', N'U') IS NOT NULL DROP TABLE dbo.[step_score_table];
GO

IF OBJECT_ID(N'dbo.[v_monthly_homo_window]', N'V') IS NOT NULL DROP VIEW dbo.[v_monthly_homo_window];
GO

CREATE VIEW dbo.[v_monthly_homo_window] AS
SELECT
    [month_number], [year], [month], [sample_size], [sample_mean], [sample_variance], [sample_std],
    [adjacent_test_result], [adjacent_p_value], [anova_tests_count], [boundary_break_detected], [break_month],
    [window_start], [window_end], [window_size], [homo_window], [pooled_sample_size], [pooled_mean], [pooled_std]
FROM dbo.[monthly_homo_window];
GO

IF OBJECT_ID(N'dbo.[v_step_score_table]', N'V') IS NOT NULL DROP VIEW dbo.[v_step_score_table];
GO

CREATE VIEW dbo.[v_step_score_table] AS
WITH duo_distinct AS (
    SELECT DISTINCT
        [duo],
        [score],
        [country],
        [language],
        [gerne],
        [group]
    FROM dbo.[duo_list]
),
base_data AS (
    SELECT
        ROW_NUMBER() OVER (ORDER BY mn.[number], g.[singer], g.[song]) AS [row_id],
        ROW_NUMBER() OVER (
            PARTITION BY
                mn.[number],
                g.[singer] COLLATE Latin1_General_BIN2,
                COALESCE(g.[song], N'') COLLATE Latin1_General_BIN2,
                COALESCE(NULLIF(TRIM(g.[label]), N''), N'') COLLATE Latin1_General_BIN2
            ORDER BY g.[lyrics], g.[melody], g.[memory], g.[feeling]
        ) AS [key_seq],
        g.[singer],
        g.[song],
        mn.[number] AS [month_number],
        g.[year],
        g.[month],
        g.[lyrics],
        g.[melody],
        g.[memory],
        g.[feeling],
        NULLIF(TRIM(g.[label]), N'') AS [label],
        COALESCE(dl.[score], sl.[score], 75) AS [fallback_score],
        COALESCE(sl.[country], dl.[country], N'') AS [country],
        COALESCE(sl.[language], dl.[language], N'') AS [language],
        COALESCE(sl.[gerne], dl.[gerne], N'') AS [gerne],
        COALESCE(sl.[group], dl.[group], N'') AS [group],
        MAX(CASE WHEN g.[lyrics] > 0 THEN 1 ELSE 0 END) OVER (
            PARTITION BY TRIM(g.[singer]), TRIM(COALESCE(g.[song], N''))
        ) AS [has_graded_history]
    FROM dbo.[musik_original_grade] g
    JOIN dbo.[month_number] mn
        ON g.[year] = mn.[year] AND g.[month] = mn.[month]
    LEFT JOIN dbo.[singer_list] sl
        ON g.[singer] = sl.[singer]
    LEFT JOIN duo_distinct dl
        ON g.[singer] = dl.[duo]
),
joined_pn AS (
    SELECT
        b.[row_id],
        b.[key_seq],
        b.[singer],
        b.[song],
        b.[month_number],
        b.[year],
        b.[month],
        CASE
            WHEN b.[label] IS NOT NULL THEN NULL
            ELSE COALESCE(pn.[singer_score], b.[fallback_score])
        END AS [singer_score],
        b.[lyrics],
        b.[melody],
        b.[memory],
        b.[feeling],
        b.[label],
        b.[country],
        b.[language],
        b.[gerne],
        b.[group],
        b.[has_graded_history],
        CASE WHEN b.[label] IS NOT NULL THEN NULL ELSE pn.[projection_score] END AS [pn_projection_score],
        pn.[homo_window] AS [pn_homo_window],
        pn.[pooled_mean] AS [pn_pooled_mean],
        pn.[pooled_std] AS [pn_pooled_std],
        pn.[z_score] AS [pn_z_score],
        pn.[percentile] AS [pn_percentile]
    FROM base_data b
    LEFT JOIN dbo.[step_score_python_normalization] pn
        ON b.[month_number] = pn.[month_number]
       AND b.[singer] COLLATE Latin1_General_BIN2 = pn.[singer] COLLATE Latin1_General_BIN2
       AND COALESCE(b.[song], N'') COLLATE Latin1_General_BIN2 = COALESCE(pn.[song], N'') COLLATE Latin1_General_BIN2
       AND COALESCE(b.[label], N'') COLLATE Latin1_General_BIN2 = COALESCE(pn.[label], N'') COLLATE Latin1_General_BIN2
       AND b.[key_seq] = pn.[key_seq]
),
scored_data AS (
    SELECT
        b.*,
        CASE
            WHEN b.[label] IS NOT NULL THEN NULL
            WHEN b.[lyrics] IS NOT NULL AND b.[melody] IS NOT NULL AND b.[memory] IS NOT NULL AND b.[feeling] IS NOT NULL
            THEN ROUND(b.[singer_score] * 0.15 + b.[lyrics] * 0.10 + b.[melody] * 0.15 + b.[memory] * 0.20 + b.[feeling] * 0.40, 2)
            ELSE NULL
        END AS [original_score]
    FROM joined_pn b
),
with_lag AS (
    SELECT
        s.*,
        CASE
            WHEN s.[original_score] IS NOT NULL THEN
                LAG(s.[original_score]) OVER (
                    PARTITION BY
                        s.[singer] COLLATE Latin1_General_BIN2,
                        s.[song] COLLATE Latin1_General_BIN2,
                        CASE WHEN s.[original_score] IS NOT NULL THEN 1 ELSE 0 END
                    ORDER BY s.[month_number], s.[row_id]
                )
            ELSE NULL
        END AS [prev_original_score]
    FROM scored_data s
),
projected_data AS (
    SELECT
        s.*,
        s.[pn_projection_score] AS [projection_score],
        CASE
            WHEN s.[label] IS NOT NULL THEN COALESCE(CAST(lrs.[score] AS DECIMAL(10, 2)), CAST(0.00 AS DECIMAL(10, 2)))
            ELSE COALESCE(s.[pn_projection_score], CAST(0.00 AS DECIMAL(10, 2)))
        END AS [base_relative_score],
        CASE
            WHEN s.[label] IS NOT NULL THEN COALESCE(lrs.[reward], 0.0)
            WHEN s.[original_score] > 85.0 OR s.[feeling] > 90.0 THEN 1.0
            WHEN s.[original_score] > 80.0 OR s.[feeling] > 85.0 THEN 0.5
            ELSE 0.0
        END AS [base_reward],
        CASE
            WHEN s.[label] IS NOT NULL THEN NULL
            WHEN s.[original_score] IS NOT NULL AND s.[prev_original_score] IS NOT NULL
            THEN ROUND(s.[original_score] - s.[prev_original_score], 2)
            ELSE NULL
        END AS [progress],
        CASE WHEN s.[original_score] IS NOT NULL THEN s.[pn_homo_window] ELSE NULL END AS [homo_window],
        CASE WHEN s.[original_score] IS NOT NULL THEN s.[pn_pooled_mean] ELSE NULL END AS [pooled_mean],
        CASE WHEN s.[original_score] IS NOT NULL THEN s.[pn_pooled_std] ELSE NULL END AS [pooled_std],
        CASE WHEN s.[original_score] IS NOT NULL THEN s.[pn_z_score] ELSE NULL END AS [z_score],
        CASE WHEN s.[original_score] IS NOT NULL THEN s.[pn_percentile] ELSE NULL END AS [percentile]
    FROM with_lag s
    LEFT JOIN dbo.[label_reward_score] lrs
        ON s.[label] = lrs.[label]
),
with_acc AS (
    SELECT
        p.*,
        CASE
            WHEN p.[song] IS NULL OR TRIM(p.[song]) = N'' THEN NULL
            ELSE ROUND(SUM(p.[base_relative_score]) OVER (
                PARTITION BY LOWER(p.[singer]), LOWER(p.[song])
                ORDER BY p.[month_number], p.[row_id]
                ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
            ), 2)
        END AS [song_accumulated_score],
        ROUND(p.[base_reward] + CASE WHEN p.[progress] IS NOT NULL AND p.[progress] > 0 THEN 0.5 ELSE 0.0 END, 2) AS [reward]
    FROM projected_data p
)
SELECT
    r.[row_id],
    r.[singer],
    r.[song],
    r.[month_number],
    r.[year],
    r.[month],
    r.[singer_score],
    r.[lyrics],
    r.[melody],
    r.[memory],
    r.[feeling],
    r.[label],
    r.[original_score],
    r.[projection_score],
    r.[base_relative_score] AS [relative_score],
    r.[progress],
    r.[reward],
    r.[song_accumulated_score],
    r.[country],
    r.[language],
    r.[gerne],
    r.[group],
    CASE
        WHEN r.[singer] IS NULL OR TRIM(r.[singer]) = N'' OR r.[song] IS NULL OR TRIM(r.[song]) = N'' THEN NULL
        WHEN r.[lyrics] IS NOT NULL THEN N'Graded'
        WHEN r.[has_graded_history] = 1 THEN N'Graded Before'
        ELSE N'No Score Yet'
    END AS [Grade Status],
    r.[homo_window] AS [homo window],
    r.[pooled_mean] AS [Pooled Mean],
    r.[pooled_std] AS [Pooled Std],
    r.[z_score] AS [Z Score],
    r.[percentile] AS [Percentile],
    r.[progress] AS [進退步],
    r.[reward] AS [獎懲],
    r.[song_accumulated_score] AS [累計相對積分],
    r.[song_accumulated_score] AS [累積相對積分],
    r.[song_accumulated_score] AS [累積積分]
FROM with_acc r;
GO
