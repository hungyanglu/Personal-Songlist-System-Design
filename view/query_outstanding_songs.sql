-- ==========================================================================
-- 優秀歌曲查詢 (Query Outstanding Songs)
-- Provides queries for top-ranked and outstanding songs:
--   Part 1: Songs ranked by Total Score (總分) DESC
--   Part 2: Songs ranked by Feeling Score (當下感受) DESC
--   Part 3: Songs grouped by Singer
--   Part 4: Feeling Score Frequency Distribution
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

-- Part 1: Top Songs Ranked by Total Score
IF OBJECT_ID(N'dbo.[v_outstanding_songs_by_score]', N'V') IS NOT NULL DROP VIEW dbo.[v_outstanding_songs_by_score];
GO

CREATE VIEW dbo.[v_outstanding_songs_by_score] AS
SELECT
    ROW_NUMBER() OVER (ORDER BY [original_score] DESC, [feeling] DESC, [melody] DESC) AS [名次],
    [singer] AS [歌手],
    [song] AS [歌曲],
    [year] AS [年分],
    [month] AS [月份],
    ROW_NUMBER() OVER (PARTITION BY [singer], [song] ORDER BY [month_number], [row_id]) AS [次數],
    [singer_score] AS [歌手資歷(15)],
    [lyrics] AS [歌詞(10)],
    [melody] AS [旋律(15)],
    [memory] AS [韻味(20)],
    [feeling] AS [當下感受(40)],
    [original_score] AS [總分],
    [進退步],
    [獎懲],
    [relative_score] AS [單次積分],
    [累積相對積分] AS [累積積分]
FROM dbo.[v_step_score_table]
WHERE [original_score] IS NOT NULL;
GO

-- Part 2: Top Songs Ranked by Feeling (當下感受)
IF OBJECT_ID(N'dbo.[v_outstanding_songs_by_feeling]', N'V') IS NOT NULL DROP VIEW dbo.[v_outstanding_songs_by_feeling];
GO

CREATE VIEW dbo.[v_outstanding_songs_by_feeling] AS
SELECT
    ROW_NUMBER() OVER (ORDER BY [feeling] DESC, [original_score] DESC) AS [名次],
    [singer] AS [歌手],
    [song] AS [歌曲],
    [year] AS [年分],
    [month] AS [月份],
    ROW_NUMBER() OVER (PARTITION BY [singer], [song] ORDER BY [month_number], [row_id]) AS [次數],
    [singer_score] AS [歌手資歷(15)],
    [lyrics] AS [歌詞(10)],
    [melody] AS [旋律(15)],
    [memory] AS [韻味(20)],
    [feeling] AS [當下感受(40)],
    [original_score] AS [總分],
    [進退步],
    [獎懲],
    [relative_score] AS [單次積分],
    [累積相對積分] AS [累積積分]
FROM dbo.[v_step_score_table]
WHERE [original_score] IS NOT NULL;
GO

-- Part 3: Songs Grouped Alphabetically by Singer
IF OBJECT_ID(N'dbo.[v_songs_by_singer]', N'V') IS NOT NULL DROP VIEW dbo.[v_songs_by_singer];
GO

CREATE VIEW dbo.[v_songs_by_singer] AS
SELECT
    [singer] AS [歌手],
    [song] AS [歌曲],
    [year] AS [年分],
    [month] AS [月份],
    ROW_NUMBER() OVER (PARTITION BY [singer], [song] ORDER BY [month_number], [row_id]) AS [次數],
    [singer_score] AS [歌手資歷(15)],
    [lyrics] AS [歌詞(10)],
    [melody] AS [旋律(15)],
    [memory] AS [韻味(20)],
    [feeling] AS [當下感受(40)],
    [original_score] AS [總分],
    [進退步],
    [獎懲],
    [relative_score] AS [單次積分],
    [累積相對積分] AS [累積積分]
FROM dbo.[v_step_score_table]
WHERE [original_score] IS NOT NULL;
GO

-- Part 4: Feeling Score Frequency Distribution
IF OBJECT_ID(N'dbo.[v_feeling_score_distribution]', N'V') IS NOT NULL DROP VIEW dbo.[v_feeling_score_distribution];
GO

CREATE VIEW dbo.[v_feeling_score_distribution] AS
SELECT
    [feeling] AS [當下感受],
    COUNT(*) AS [次數]
FROM dbo.[v_step_score_table]
WHERE [feeling] IS NOT NULL
GROUP BY [feeling];
GO
