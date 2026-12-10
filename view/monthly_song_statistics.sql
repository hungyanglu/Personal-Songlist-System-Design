-- ==========================================================================
-- 歷年月歌曲統計 (Monthly & Annual Song Statistics)
-- Aggregates monthly and annual metrics based on dimension tables:
--   Part 1: Monthly Song Count & Average Attribute Scores
--   Part 2: Annual Overview (Country count, Genre count, Singer count, Song count, Averages)
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

-- Part 1: Monthly Statistics View
IF OBJECT_ID(N'dbo.[v_monthly_song_statistics]', N'V') IS NOT NULL DROP VIEW dbo.[v_monthly_song_statistics];
GO

CREATE VIEW dbo.[v_monthly_song_statistics] AS
SELECT
    [year] AS [年分],
    [month] AS [月份],
    COUNT(*) AS [歌曲數量],
    ROUND(AVG(CAST([singer_score] AS FLOAT)), 2) AS [歌手資歷],
    ROUND(AVG([lyrics]), 2) AS [歌詞],
    ROUND(AVG([melody]), 2) AS [旋律],
    ROUND(AVG([memory]), 2) AS [韻味],
    ROUND(AVG([feeling]), 2) AS [當下感受],
    ROUND(AVG([original_score]), 2) AS [總分]
FROM dbo.[v_step_score_table]
WHERE [original_score] IS NOT NULL
GROUP BY [year], [month];
GO

-- Part 2: Annual Statistics View
IF OBJECT_ID(N'dbo.[v_annual_song_overview]', N'V') IS NOT NULL DROP VIEW dbo.[v_annual_song_overview];
GO

CREATE VIEW dbo.[v_annual_song_overview] AS
SELECT
    s.[year] AS [年分],
    COUNT(DISTINCT s.[country]) AS [國家數量],
    COUNT(DISTINCT CONCAT(s.[language], N'-', s.[gerne])) AS [種類數量],
    COUNT(DISTINCT s.[singer]) AS [歌手數量],
    COUNT(DISTINCT CONCAT(s.[singer], N'_', s.[song])) AS [歌曲數量],
    ROUND(AVG(CAST(s.[singer_score] AS FLOAT)), 2) AS [歌手資歷],
    ROUND(AVG(s.[lyrics]), 2) AS [歌詞],
    ROUND(AVG(s.[melody]), 2) AS [旋律],
    ROUND(AVG(s.[memory]), 2) AS [韻味],
    ROUND(AVG(s.[feeling]), 2) AS [當下感受],
    ROUND(AVG(s.[original_score]), 2) AS [總分]
FROM dbo.[v_step_score_table] s
WHERE s.[original_score] IS NOT NULL
GROUP BY s.[year];
GO
