-- ==========================================================================
-- Award Summary Views (獎項整理)
-- Built from dimension tables (musik_original_grade, special_award, award_list)
-- and views (v_annual_song_ranking, v_annual_singer_ranking, v_step_score_table).
-- Compatible with Microsoft SQL Server (T-SQL)
-- ==========================================================================

-- 1. Monthly Outstanding Song (月度優秀歌曲)
IF OBJECT_ID(N'dbo.[v_award_monthly_outstanding_song]', N'V') IS NOT NULL DROP VIEW dbo.[v_award_monthly_outstanding_song];
GO
CREATE VIEW dbo.[v_award_monthly_outstanding_song] AS
WITH base AS (
    SELECT
        [year] AS [年],
        [month] AS [月],
        [song] AS [歌曲],
        [singer] AS [歌手]
    FROM dbo.[musik_original_grade]
    WHERE NULLIF(TRIM([label]), N'') = N'月'
)
SELECT
    [年],
    [月],
    [歌曲],
    [歌手],
    COUNT(*) OVER (PARTITION BY [歌曲] ORDER BY [年], [月] ROWS UNBOUNDED PRECEDING) AS [次數]
FROM base;
GO

-- 2. Special Contribution Award (特殊貢獻)
IF OBJECT_ID(N'dbo.[v_award_special_contribution]', N'V') IS NOT NULL DROP VIEW dbo.[v_award_special_contribution];
GO
CREATE VIEW dbo.[v_award_special_contribution] AS
SELECT
    [name] AS [歌手],
    [award] AS [歌曲],
    [year] AS [年分],
    CONCAT([year], N'特殊貢獻(', [item], N')') AS [獎項]
FROM dbo.[special_award];
GO

-- 3. Most Outstanding Song (優秀歌曲)
IF OBJECT_ID(N'dbo.[v_award_most_outstanding_song]', N'V') IS NOT NULL DROP VIEW dbo.[v_award_most_outstanding_song];
GO
CREATE VIEW dbo.[v_award_most_outstanding_song] AS
SELECT
    TRIM([label]) AS [獎項],
    [song] AS [歌曲],
    [year] AS [年分]
FROM dbo.[musik_original_grade]
WHERE TRIM([label]) LIKE N'%優秀歌曲%';
GO

-- 4. Best Song of the Year (年度最佳歌曲)
IF OBJECT_ID(N'dbo.[v_award_best_song]', N'V') IS NOT NULL DROP VIEW dbo.[v_award_best_song];
GO
CREATE VIEW dbo.[v_award_best_song] AS
SELECT
    TRIM(g.[label]) AS [獎項],
    g.[singer] AS [歌手],
    g.[song] AS [歌曲],
    asr.[歌曲積分] AS [積分]
FROM dbo.[musik_original_grade] g
LEFT JOIN dbo.[v_annual_song_ranking] asr
    ON asr.[歌手(歌)] = g.[singer]
    AND asr.[歌曲] = g.[song]
    AND asr.[歌曲年分] = g.[year]
WHERE TRIM(g.[label]) LIKE N'%最佳歌曲%'
  AND TRIM(g.[label]) NOT LIKE N'%上半年%'
  AND TRIM(g.[label]) NOT LIKE N'%下半年%';
GO

-- 5. Half-Year Best Song (半年最佳歌曲)
IF OBJECT_ID(N'dbo.[v_award_half_year_best_song]', N'V') IS NOT NULL DROP VIEW dbo.[v_award_half_year_best_song];
GO
CREATE VIEW dbo.[v_award_half_year_best_song] AS
SELECT
    TRIM([label]) AS [獎項],
    [song] AS [歌曲],
    [year] AS [年分]
FROM dbo.[musik_original_grade]
WHERE TRIM([label]) LIKE N'%上半年最佳歌曲%'
   OR TRIM([label]) LIKE N'%下半年最佳歌曲%';
GO

-- 6. Best Rookie of the Year (最佳新秀)
IF OBJECT_ID(N'dbo.[v_award_best_rookie]', N'V') IS NOT NULL DROP VIEW dbo.[v_award_best_rookie];
GO
CREATE VIEW dbo.[v_award_best_rookie] AS
SELECT
    CONCAT(al.[year], N'最佳新秀') AS [獎項],
    al.[name] AS [歌手],
    asr.[獎懲] AS [分數]
FROM dbo.[award_list] al
LEFT JOIN dbo.[v_annual_singer_ranking] asr
    ON asr.[歌手] = al.[name]
    AND asr.[年分] = al.[year]
WHERE al.[item] = N'rookie'
  AND al.[award] = N'V';
GO

-- 7. Progress Award (進步獎)
IF OBJECT_ID(N'dbo.[v_award_progress_award]', N'V') IS NOT NULL DROP VIEW dbo.[v_award_progress_award];
GO
CREATE VIEW dbo.[v_award_progress_award] AS
SELECT
    CONCAT(g.[year], N'進步獎') AS [獎項],
    g.[singer] AS [歌手],
    asr.[獎懲] AS [前一年分數]
FROM (
    SELECT DISTINCT [year], [singer]
    FROM dbo.[musik_original_grade]
    WHERE TRIM([label]) LIKE N'%進步獎%'
) g
LEFT JOIN dbo.[v_annual_singer_ranking] asr
    ON asr.[歌手] = g.[singer]
    AND asr.[年分] = g.[year] - 1;
GO

-- 8. Best Singer of the Year / MVP (最佳歌手)
IF OBJECT_ID(N'dbo.[v_award_best_singer]', N'V') IS NOT NULL DROP VIEW dbo.[v_award_best_singer];
GO
CREATE VIEW dbo.[v_award_best_singer] AS
SELECT
    CONCAT(al.[year], N'最佳歌手') AS [獎項],
    al.[name] AS [歌手],
    asr.[獎懲] AS [分數]
FROM dbo.[award_list] al
LEFT JOIN dbo.[v_annual_singer_ranking] asr
    ON asr.[歌手] = al.[name]
    AND asr.[年分] = al.[year]
WHERE al.[item] = N'MVP'
  AND al.[award] = N'V';
GO

-- 9. Rookie Nominees (最佳新秀入圍名單)
IF OBJECT_ID(N'dbo.[v_award_rookie_nominees]', N'V') IS NOT NULL DROP VIEW dbo.[v_award_rookie_nominees];
GO
CREATE VIEW dbo.[v_award_rookie_nominees] AS
SELECT
    al.[year] AS [年分],
    al.[name] AS [歌手],
    asr.[獎懲],
    CASE WHEN al.[award] = N'V' THEN N'V' ELSE NULL END AS [獲獎]
FROM dbo.[award_list] al
LEFT JOIN dbo.[v_annual_singer_ranking] asr
    ON asr.[年分] = al.[year]
    AND asr.[歌手] = al.[name]
WHERE al.[item] = N'rookie';
GO

-- 10. MVP Nominees (最佳歌手 / MVP 入圍名單)
IF OBJECT_ID(N'dbo.[v_award_mvp_nominees]', N'V') IS NOT NULL DROP VIEW dbo.[v_award_mvp_nominees];
GO
CREATE VIEW dbo.[v_award_mvp_nominees] AS
SELECT
    al.[year] AS [年分],
    al.[name] AS [歌手],
    asr.[獎懲],
    COUNT(*) OVER (PARTITION BY al.[name] ORDER BY al.[year] ROWS UNBOUNDED PRECEDING) AS [次數],
    CASE WHEN al.[award] = N'V' THEN N'V' ELSE NULL END AS [獲獎]
FROM dbo.[award_list] al
LEFT JOIN dbo.[v_annual_singer_ranking] asr
    ON asr.[年分] = al.[year]
    AND asr.[歌手] = al.[name]
WHERE al.[item] = N'MVP';
GO
