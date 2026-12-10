-- ==========================================================================
-- 2.3 Rank of genre each year (逐年排名 - 類型排名 - annual_genre_ranking.sql)
-- Matches Excel [逐年排名] Cols AB-AI:
--   - [類型歌曲數] counts rows in v_annual_song_ranking per (year, genre) matching COUNTIFS(Y:Y, AD2, V:V, AC2).
--   - [類型歌手數] counts distinct singers in v_step_score_table per (year, genre).
--   - Influence score: (songs/max)*40 + (singers/max)*30 + (reward/max)*20 + (score/max)*10 (unrounded float).
--   - Standard competition ranking RANK() by [類型影響力] DESC.
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

IF OBJECT_ID(N'dbo.[v_annual_genre_ranking]', N'V') IS NOT NULL DROP VIEW dbo.[v_annual_genre_ranking];
GO

CREATE VIEW dbo.[v_annual_genre_ranking] AS
WITH step_genre AS (
    SELECT
        [year],
        CONCAT([language], N'-', [gerne]) AS [language_genre],
        ROUND(SUM([reward]), 2) AS [total_reward],
        ROUND(SUM([relative_score]), 2) AS [total_points],
        COUNT(DISTINCT [singer]) AS [singer_count]
    FROM dbo.[v_step_score_table]
    WHERE [language] IS NOT NULL AND [language] <> N''
      AND [gerne] IS NOT NULL AND [gerne] <> N''
    GROUP BY [year], [language], [gerne]
),
song_genre AS (
    SELECT
        [歌曲年分] AS [year],
        [歌曲語言-類型] AS [language_genre],
        COUNT(*) AS [song_count]
    FROM dbo.[v_annual_song_ranking]
    WHERE [歌曲語言-類型] IS NOT NULL AND [歌曲語言-類型] <> N''
    GROUP BY [歌曲年分], [歌曲語言-類型]
),
genre_summary AS (
    SELECT
        sg.[year],
        sg.[language_genre],
        sg.[total_reward],
        sg.[total_points],
        sg.[singer_count],
        COALESCE(sng.[song_count], 0) AS [song_count]
    FROM step_genre sg
    LEFT JOIN song_genre sng
        ON sg.[year] = sng.[year] AND sg.[language_genre] = sng.[language_genre]
),
genre_maxes AS (
    SELECT
        [year],
        MAX([total_reward]) AS [max_reward],
        MAX([total_points]) AS [max_points],
        MAX([singer_count]) AS [max_singers],
        MAX([song_count]) AS [max_songs]
    FROM genre_summary
    GROUP BY [year]
),
genre_influence AS (
    SELECT
        gs.[year] AS [類型年分],
        gs.[language_genre] AS [語言-類型],
        gs.[total_reward] AS [類型積分],
        gs.[total_points] AS [類型總分],
        gs.[singer_count] AS [類型歌手數],
        gs.[song_count] AS [類型歌曲數],
        (
            (CAST(gs.[song_count] AS FLOAT) / NULLIF(gm.[max_songs], 0)) * 40.0 +
            (CAST(gs.[singer_count] AS FLOAT) / NULLIF(gm.[max_singers], 0)) * 30.0 +
            (gs.[total_reward] / NULLIF(gm.[max_reward], 0)) * 20.0 +
            (gs.[total_points] / NULLIF(gm.[max_points], 0)) * 10.0
        ) AS [類型影響力]
    FROM genre_summary gs
    JOIN genre_maxes gm ON gs.[year] = gm.[year]
)
SELECT
    RANK() OVER (
        PARTITION BY [類型年分]
        ORDER BY [類型影響力] DESC
    ) AS [類型名次],
    [語言-類型],
    [類型積分],
    [類型年分],
    [類型歌手數],
    [類型歌曲數],
    [類型總分],
    [類型影響力]
FROM genre_influence;
GO
