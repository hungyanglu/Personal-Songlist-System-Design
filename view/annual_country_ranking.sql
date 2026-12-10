-- ==========================================================================
-- 2.4 Rank of country each year (逐年排名 - 國家排名 - annual_country_ranking.sql)
-- Matches Excel [逐年排名] Cols AK-AR:
--   - [國家積分], [國家總分] aggregated from v_step_score_table by [year], [country].
--   - [國家歌手數] counts singers per (year, country) in v_annual_singer_ranking (COUNTIFS(O:O, AM2, D:D, AL2)).
--   - [國家歌曲數] counts songs per (year, country) in v_annual_song_ranking (COUNTIFS(X:X, AM2, V:V, AL2)).
--   - Influence score: (songs/max)*40 + (singers/max)*30 + (reward/max)*20 + (score/max)*10 (unrounded float).
--   - Standard competition ranking RANK() by [國家影響力] DESC.
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

IF OBJECT_ID(N'dbo.[v_annual_country_ranking]', N'V') IS NOT NULL DROP VIEW dbo.[v_annual_country_ranking];
GO

CREATE VIEW dbo.[v_annual_country_ranking] AS
WITH step_country AS (
    SELECT
        [year],
        [country],
        ROUND(SUM([reward]), 2) AS [total_reward],
        ROUND(SUM([relative_score]), 2) AS [total_points]
    FROM dbo.[v_step_score_table]
    WHERE [country] IS NOT NULL AND [country] <> N''
    GROUP BY [year], [country]
),
singer_country AS (
    SELECT
        [年分] AS [year],
        [國家] AS [country],
        COUNT(*) AS [singer_count]
    FROM dbo.[v_annual_singer_ranking]
    WHERE [國家] IS NOT NULL AND [國家] <> N''
    GROUP BY [年分], [國家]
),
song_country AS (
    SELECT
        [歌曲年分] AS [year],
        [歌曲國家] AS [country],
        COUNT(*) AS [song_count]
    FROM dbo.[v_annual_song_ranking]
    WHERE [歌曲國家] IS NOT NULL AND [歌曲國家] <> N''
    GROUP BY [歌曲年分], [歌曲國家]
),
country_summary AS (
    SELECT
        sc.[year],
        sc.[country],
        sc.[total_reward],
        sc.[total_points],
        COALESCE(snc.[singer_count], 0) AS [singer_count],
        COALESCE(sgc.[song_count], 0) AS [song_count]
    FROM step_country sc
    LEFT JOIN singer_country snc ON sc.[year] = snc.[year] AND sc.[country] = snc.[country]
    LEFT JOIN song_country sgc ON sc.[year] = sgc.[year] AND sc.[country] = sgc.[country]
),
country_maxes AS (
    SELECT
        [year],
        MAX([total_reward]) AS [max_reward],
        MAX([total_points]) AS [max_points],
        MAX([singer_count]) AS [max_singers],
        MAX([song_count]) AS [max_songs]
    FROM country_summary
    GROUP BY [year]
),
country_influence AS (
    SELECT
        cs.[year] AS [國家年分],
        cs.[country] AS [國家],
        cs.[total_reward] AS [國家積分],
        cs.[total_points] AS [國家總分],
        cs.[singer_count] AS [國家歌手數],
        cs.[song_count] AS [國家歌曲數],
        (
            (CAST(cs.[song_count] AS FLOAT) / NULLIF(cm.[max_songs], 0)) * 40.0 +
            (CAST(cs.[singer_count] AS FLOAT) / NULLIF(cm.[max_singers], 0)) * 30.0 +
            (cs.[total_reward] / NULLIF(cm.[max_reward], 0)) * 20.0 +
            (cs.[total_points] / NULLIF(cm.[max_points], 0)) * 10.0
        ) AS [國家影響力]
    FROM country_summary cs
    JOIN country_maxes cm ON cs.[year] = cm.[year]
)
SELECT
    RANK() OVER (
        PARTITION BY [國家年分]
        ORDER BY [國家影響力] DESC
    ) AS [國家名次],
    [國家],
    [國家積分],
    [國家年分],
    [國家歌手數],
    [國家歌曲數],
    [國家總分],
    [國家影響力]
FROM country_influence;
GO
