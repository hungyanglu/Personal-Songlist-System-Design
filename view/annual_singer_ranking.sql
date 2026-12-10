-- ==========================================================================
-- 2.1 Rank of singer each year (逐年排名 - 歌手排名 - annual_singer_ranking.sql)
-- Reproduces exact logic & formulas of [逐年排名] (Cols A-P) in [musik original grade calculation.xlsx]:
--   - Separates duos via dbo.[duo_list] (counts, rewards, and relative scores added to each member).
--   - Includes qualified zero-appearance rookie years across [debut_year .. MAX(year)].
--   - Rookie qualification rules:
--       * 2011 is baseline (never rookie).
--       * 2011 debuts do NOT qualify as rookie in 2012 (special regulation).
--       * Within 2 years of debut, hasn't already won rookie in an earlier year.
--       * If an artist wins rookie in (debut_year + 1 .. debut_year + 2), their debut year is NOT marked rookie.
--       * Eligible when year = debut_year, prior_career_count < 3, or (year = debut_year + 1 AND debut_month >= 10).
--   - [進退步] (Col I) matches exact Excel formula:
--       =IF(E="","",IF(D=2011,"",IF(L="rookie","",IFERROR(ROUND(G-SUMIFS(G,E,E,H,H-1),2),""))))
--       i.e., NULL in 2011 or when [新人年] = 'rookie'; otherwise current reward minus prior row reward (0 if times=1).
--   - Standard competition ranking RANK() for 歌手排名, 新秀排名, 進步獎排名 with tie-breaker:
--       reward DESC, song_count DESC, points DESC, debut_year DESC, debut_month DESC.
--   - [獎項] combines 進步獎, rookie (得獎/入圍), MVP (得獎/入圍).
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

IF OBJECT_ID(N'dbo.[v_annual_singer_ranking]', N'V') IS NOT NULL DROP VIEW dbo.[v_annual_singer_ranking];
GO

CREATE VIEW dbo.[v_annual_singer_ranking] AS
WITH expanded_step AS (
    SELECT
        g.[year],
        g.[month],
        g.[singer],
        g.[reward],
        g.[relative_score],
        g.[country],
        g.[language]
    FROM dbo.[v_step_score_table] g
    WHERE NOT EXISTS (SELECT 1 FROM dbo.[duo_list] dl WHERE dl.[duo] = g.[singer])
    UNION ALL
    SELECT
        g.[year],
        g.[month],
        dl.[name] AS [singer],
        g.[reward],
        g.[relative_score],
        COALESCE(sl.[country], g.[country]) AS [country],
        COALESCE(sl.[language], g.[language]) AS [language]
    FROM dbo.[v_step_score_table] g
    JOIN dbo.[duo_list] dl ON g.[singer] = dl.[duo]
    LEFT JOIN dbo.[singer_list] sl ON dl.[name] = sl.[singer]
),
singer_debut_ranked AS (
    SELECT
        [singer],
        [year] AS [debut_year],
        [month] AS [debut_month],
        ROW_NUMBER() OVER (PARTITION BY [singer] ORDER BY [year] ASC, [month] ASC) AS [rn]
    FROM expanded_step
),
singer_debuts AS (
    SELECT
        d.[singer],
        d.[debut_year],
        CAST(d.[debut_month] AS INT) AS [debut_month],
        COALESCE(sl.[country], N'') AS [country],
        COALESCE(sl.[language], N'') AS [language],
        rw.[win_year] AS [rookie_win_year]
    FROM singer_debut_ranked d
    LEFT JOIN dbo.[singer_list] sl ON d.[singer] = sl.[singer]
    LEFT JOIN (
        SELECT [name] AS [singer], MIN([year]) AS [win_year]
        FROM dbo.[award_list]
        WHERE [item] = N'rookie' AND [award] = N'V'
        GROUP BY [name]
    ) rw ON d.[singer] = rw.[singer]
    WHERE d.[rn] = 1
),
distinct_years AS (
    SELECT DISTINCT [year] FROM dbo.[v_step_score_table]
),
singer_year_grid AS (
    SELECT
        y.[year],
        sd.[singer],
        sd.[debut_year],
        sd.[debut_month],
        sd.[country],
        sd.[language],
        sd.[rookie_win_year]
    FROM singer_debuts sd
    JOIN distinct_years y ON y.[year] >= sd.[debut_year]
),
singer_year_stats AS (
    SELECT
        [year],
        [singer],
        COUNT(*) AS [song_count],
        ROUND(SUM([reward]), 2) AS [total_reward],
        ROUND(SUM([relative_score]), 2) AS [total_score]
    FROM expanded_step
    GROUP BY [year], [singer]
),
career_grid AS (
    SELECT
        g.[year],
        g.[singer],
        g.[debut_year],
        g.[debut_month],
        g.[country],
        g.[language],
        g.[rookie_win_year],
        COALESCE(s.[song_count], 0) AS [song_count],
        COALESCE(s.[total_reward], 0.0) AS [total_reward],
        COALESCE(s.[total_score], 0.0) AS [total_score],
        COALESCE(SUM(COALESCE(s.[song_count], 0)) OVER (
            PARTITION BY g.[singer]
            ORDER BY g.[year] ASC
            ROWS BETWEEN UNBOUNDED PRECEDING AND 1 PRECEDING
        ), 0) AS [prior_career_count]
    FROM singer_year_grid g
    LEFT JOIN singer_year_stats s ON g.[year] = s.[year] AND g.[singer] = s.[singer]
),
rookie_evaluated AS (
    SELECT
        cg.*,
        CASE
            WHEN cg.[year] = 2011 THEN N''
            WHEN cg.[year] = 2012 AND cg.[debut_year] = 2011 THEN N''
            WHEN (cg.[year] - cg.[debut_year] <= 2)
                 AND (cg.[rookie_win_year] IS NULL OR cg.[rookie_win_year] >= cg.[year])
                 AND NOT (
                     cg.[rookie_win_year] IS NOT NULL
                     AND cg.[rookie_win_year] > cg.[debut_year]
                     AND cg.[rookie_win_year] <= cg.[debut_year] + 2
                     AND cg.[year] = cg.[debut_year]
                 )
                 AND (
                     cg.[year] = cg.[debut_year]
                     OR cg.[prior_career_count] < 3
                     OR (cg.[year] = cg.[debut_year] + 1 AND cg.[debut_month] >= 10)
                 )
            THEN N'rookie'
            ELSE N''
        END AS [新人年]
    FROM career_grid cg
),
included_rows AS (
    SELECT
        re.*,
        ROW_NUMBER() OVER (PARTITION BY re.[singer] ORDER BY re.[year] ASC) AS [times],
        LAG(re.[total_reward]) OVER (PARTITION BY re.[singer] ORDER BY re.[year] ASC) AS [prev_row_reward]
    FROM rookie_evaluated re
    WHERE re.[song_count] > 0 OR re.[新人年] = N'rookie'
),
with_progress AS (
    SELECT
        ir.*,
        CASE
            WHEN ir.[year] = 2011 THEN NULL
            WHEN ir.[新人年] = N'rookie' THEN NULL
            ELSE ROUND(ir.[total_reward] - COALESCE(ir.[prev_row_reward], 0.0), 2)
        END AS [進退步]
    FROM included_rows ir
),
most_improved AS (
    SELECT DISTINCT [year], [singer]
    FROM dbo.[musik_original_grade]
    WHERE [label] LIKE N'%進步獎%'
),
combined_awards AS (
    SELECT
        [year],
        [name] AS [singer],
        CASE
            WHEN [award] = N'V' THEN CONCAT([item], N' (得獎)')
            ELSE CONCAT([item], N' (入圍)')
        END AS [award_desc],
        CASE [item]
            WHEN N'rookie' THEN 1
            WHEN N'MVP' THEN 2
            ELSE 3
        END AS [sort_order]
    FROM dbo.[award_list]
    UNION ALL
    SELECT
        [year],
        [singer],
        N'進步獎' AS [award_desc],
        0 AS [sort_order]
    FROM most_improved
),
singer_awards_aggregated AS (
    SELECT
        ca.[year],
        ca.[singer],
        STRING_AGG(ca.[award_desc], N', ') WITHIN GROUP (ORDER BY ca.[sort_order] ASC, ca.[award_desc] ASC) AS [獎項]
    FROM combined_awards ca
    GROUP BY ca.[year], ca.[singer]
),
final_matrix AS (
    SELECT
        wp.[year] AS [年分],
        wp.[singer] AS [歌手],
        wp.[song_count] AS [次數],
        wp.[total_reward] AS [獎懲],
        wp.[times],
        wp.[進退步],
        wp.[debut_year] AS [first year],
        wp.[debut_month] AS [first month],
        NULLIF(wp.[新人年], N'') AS [新人年],
        wp.[total_score] AS [積分],
        wp.[language] AS [語言],
        wp.[country] AS [國家],
        saw.[獎項]
    FROM with_progress wp
    LEFT JOIN singer_awards_aggregated saw
        ON saw.[year] = wp.[year] AND saw.[singer] = wp.[singer]
),
ranked_matrix AS (
    SELECT
        RANK() OVER (
            PARTITION BY [年分]
            ORDER BY [獎懲] DESC, [次數] DESC, [積分] DESC, [first year] DESC, [first month] DESC
        ) AS [歌手排名],
        CASE
            WHEN [年分] > 2011 AND [新人年] = N'rookie' THEN
                RANK() OVER (
                    PARTITION BY [年分], (CASE WHEN [新人年] = N'rookie' THEN 1 ELSE 0 END)
                    ORDER BY [獎懲] DESC, [次數] DESC, [積分] DESC, [first year] DESC, [first month] DESC
                )
            ELSE NULL
        END AS [新秀排名],
        CASE
            WHEN [年分] > 2011 AND [進退步] IS NOT NULL AND [進退步] > 0 THEN
                RANK() OVER (
                    PARTITION BY [年分], (CASE WHEN [進退步] > 0 THEN 1 ELSE 0 END)
                    ORDER BY [進退步] DESC, [積分] DESC
                )
            ELSE NULL
        END AS [進步獎排名],
        [年分],
        [歌手],
        [次數],
        [獎懲],
        [times],
        [進退步],
        [first year],
        [first month],
        [新人年],
        [積分],
        [語言],
        [國家],
        [獎項]
    FROM final_matrix
)
SELECT
    [歌手排名],
    [新秀排名],
    [進步獎排名],
    [年分],
    [歌手],
    [次數],
    [獎懲],
    [times],
    [進退步],
    [first year],
    [first month],
    [新人年],
    [積分],
    [語言],
    [國家],
    [獎項],
    [歌手排名] AS [rank_of_singer],
    [新秀排名] AS [rookie_rank],
    [進步獎排名] AS [most_improved_rank],
    [年分] AS [year],
    [歌手] AS [singer],
    [次數] AS [song_count],
    [獎懲] AS [reward],
    [進退步] AS [progress],
    [first year] AS [debut_year],
    [first month] AS [debut_month],
    [新人年] AS [is_rookie],
    [積分] AS [total_score],
    [語言] AS [language],
    [國家] AS [country],
    [獎項] AS [awards]
FROM ranked_matrix;
GO
