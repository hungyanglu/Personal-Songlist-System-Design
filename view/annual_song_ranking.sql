-- ==========================================================================
-- 2.2 Rank of Song each year (逐年排名 - 歌曲排名 - annual_song_ranking.sql)
-- Matches Excel [逐年排名] Cols R-Z:
--   - Excludes award-only rows where [song] is NULL or empty (no N'None' rows).
--   - Groups case-insensitively by (year, singer, song) and preserves first-appearance casing,
--     matching Excel SUMIFS / deduplication (e.g. 'shape of you', 'all falls down').
--   - Standard competition ranking RANK() by annual [歌曲積分] DESC.
--   - Top 10 average computes ROUND(AVG([歌曲積分]), 2) where [song_rank] <= 10.
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

IF OBJECT_ID(N'dbo.[v_annual_song_ranking]', N'V') IS NOT NULL DROP VIEW dbo.[v_annual_song_ranking];
GO

CREATE VIEW dbo.[v_annual_song_ranking] AS
WITH song_ranked_appearances AS (
    SELECT
        [year] AS [歌曲年分],
        [singer],
        TRIM([song]) AS [trimmed_song],
        [relative_score],
        [language],
        [country],
        [gerne],
        ROW_NUMBER() OVER (
            PARTITION BY [year], [singer], TRIM([song])
            ORDER BY [month_number] ASC, [row_id] ASC
        ) AS [first_rn]
    FROM dbo.[v_step_score_table]
    WHERE [song] IS NOT NULL AND TRIM([song]) <> N''
),
song_summary AS (
    SELECT
        [歌曲年分],
        MAX(CASE WHEN [first_rn] = 1 THEN [singer] END) AS [歌手],
        MAX(CASE WHEN [first_rn] = 1 THEN [trimmed_song] END) AS [歌曲],
        ROUND(SUM([relative_score]), 2) AS [歌曲積分],
        MAX([language]) AS [歌曲語言],
        MAX([country]) AS [歌曲國家],
        MAX(CASE WHEN NULLIF([language], N'') IS NOT NULL AND NULLIF([gerne], N'') IS NOT NULL
                 THEN CONCAT([language], N'-', [gerne])
                 ELSE N'' END) AS [歌曲語言-類型]
    FROM song_ranked_appearances
    GROUP BY [歌曲年分], [singer], [trimmed_song]
),
ranked_songs AS (
    SELECT
        ss.*,
        RANK() OVER (
            PARTITION BY ss.[歌曲年分]
            ORDER BY ss.[歌曲積分] DESC
        ) AS [song_rank]
    FROM song_summary ss
),
top10_averages AS (
    SELECT
        [歌曲年分],
        ROUND(AVG([歌曲積分]), 2) AS [top10_avg]
    FROM ranked_songs
    WHERE [song_rank] <= 10
    GROUP BY [歌曲年分]
)
SELECT
    rs.[song_rank] AS [歌曲名次],
    rs.[歌手] AS [歌手(歌)],
    rs.[歌曲],
    rs.[歌曲積分],
    rs.[歌曲年分],
    rs.[歌曲語言],
    rs.[歌曲國家],
    rs.[歌曲語言-類型],
    t10.[top10_avg] AS [Top 10平均]
FROM ranked_songs rs
LEFT JOIN top10_averages t10
    ON rs.[歌曲年分] = t10.[歌曲年分];
GO
