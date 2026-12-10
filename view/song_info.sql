-- ==========================================================================
-- Song Information Views (歌曲資料)
-- Built from dimension tables (song_list, singer_list, duo_list)
-- and views (v_historical_song_ranking, v_step_score_table).
-- Compatible with Microsoft SQL Server (T-SQL)
-- ==========================================================================

IF OBJECT_ID(N'dbo.[v_song_info]', N'V') IS NOT NULL DROP VIEW dbo.[v_song_info];
GO
CREATE VIEW dbo.[v_song_info] AS
WITH duo_distinct AS (
    SELECT
        [duo],
        MAX([country]) AS [country],
        MAX([language]) AS [language],
        MAX([gerne]) AS [gerne],
        MAX([group]) AS [group]
    FROM dbo.[duo_list]
    GROUP BY [duo]
),
mn_rng AS (
    SELECT
        [singer],
        [song],
        MIN([month_number]) AS [first_mn],
        MAX([month_number]) AS [last_mn]
    FROM dbo.[v_step_score_table]
    GROUP BY [singer], [song]
),
latest_step AS (
    SELECT
        [singer],
        [song],
        [month_number],
        [accumulated_score] AS [當月累積積分]
    FROM (
        SELECT
            [singer],
            [song],
            [month_number],
            [song_accumulated_score] AS [accumulated_score],
            ROW_NUMBER() OVER (PARTITION BY [singer], [song] ORDER BY [month_number] DESC) AS [rn]
        FROM dbo.[v_step_score_table]
    ) t
    WHERE t.[rn] = 1
),
max_mn AS (
    SELECT MAX([number]) AS [max_month_number] FROM dbo.[month_number]
)
SELECT
    sg.[singer] AS [歌手],
    sg.[song] AS [歌曲],
    COALESCE(hsg1.[語言], sl.[language], dd.[language]) AS [語言],
    COALESCE(hsg1.[國家], sl.[country], dd.[country]) AS [國家],
    COALESCE(hsg1.[風格], sl.[gerne], dd.[gerne]) AS [類型],
    COALESCE(sl.[group], dd.[group]) AS [組合],
    sg.[release_year] AS [發行],
    hsg1.[年分],
    hsg1.[月份],
    CAST(FLOOR(mn_rng.[first_mn]) AS INT) AS [代號],
    CAST(FLOOR(mn_rng.[last_mn]) AS INT) AS [最近一次],
    hsg1.[年分] + 5 AS [資格],
    hsg1.[年分] + 15 AS [期限],
    hsg1.[年分] - sg.[release_year] AS [差],
    hsg1.[名次] AS [總排],
    hsg2.[名次] AS [2015/9後],
    hsg3.[名次] AS [2020/9後],
    hsg4.[名次] AS [2023/6後],
    CASE
        WHEN CAST(FLOOR(mn_rng.[last_mn]) AS INT) <> (SELECT [max_month_number] FROM max_mn)
        THEN COUNT(*) OVER () - (
            COUNT(CASE WHEN CAST(FLOOR(mn_rng.[last_mn]) AS INT) < CAST(FLOOR(mn_rng.[last_mn]) AS INT) THEN 1 END) OVER () + 1
        )
        ELSE ls.[當月累積積分]
    END AS [當月],
    hsg1.[累積積分] AS [積分],
    hsg1.[次數(含最佳歌曲)] AS [入選],
    hsg1.[開頭次數],
    hsg1.[傳唱],
    hsg1.[總分]
FROM dbo.[song_list] sg
LEFT JOIN dbo.[v_historical_song_ranking] hsg1
    ON hsg1.[horizon_id] = 1 AND hsg1.[歌手] = sg.[singer] AND hsg1.[歌曲] = sg.[song]
LEFT JOIN dbo.[v_historical_song_ranking] hsg2
    ON hsg2.[horizon_id] = 2 AND hsg2.[歌手] = sg.[singer] AND hsg2.[歌曲] = sg.[song]
LEFT JOIN dbo.[v_historical_song_ranking] hsg3
    ON hsg3.[horizon_id] = 3 AND hsg3.[歌手] = sg.[singer] AND hsg3.[歌曲] = sg.[song]
LEFT JOIN dbo.[v_historical_song_ranking] hsg4
    ON hsg4.[horizon_id] = 4 AND hsg4.[歌手] = sg.[singer] AND hsg4.[歌曲] = sg.[song]
LEFT JOIN dbo.[singer_list] sl
    ON sl.[singer] = sg.[singer]
LEFT JOIN duo_distinct dd
    ON dd.[duo] = sg.[singer]
LEFT JOIN mn_rng
    ON mn_rng.[singer] = sg.[singer]
    AND mn_rng.[song] = sg.[song]
LEFT JOIN latest_step ls
    ON ls.[singer] = sg.[singer]
    AND ls.[song] = sg.[song];
GO

-- 2. Song Info Summary by Appearance Year (年分差、排名、傳唱、總分統計)
IF OBJECT_ID(N'dbo.[v_song_info_by_appearance_year]', N'V') IS NOT NULL DROP VIEW dbo.[v_song_info_by_appearance_year];
GO
CREATE VIEW dbo.[v_song_info_by_appearance_year] AS
SELECT
    [年分],
    AVG(CAST([差] AS FLOAT)) AS [年分差],
    AVG(CAST([總排] AS FLOAT)) AS [排名],
    SUM(COALESCE([傳唱], 0)) AS [傳唱],
    AVG(CAST([總分] AS FLOAT)) AS [總分]
FROM dbo.[v_song_info]
WHERE [年分] IS NOT NULL
GROUP BY [年分];
GO

-- 3. Song Info Summary by Release Year (發行年歌曲數統計)
IF OBJECT_ID(N'dbo.[v_song_info_by_release_year]', N'V') IS NOT NULL DROP VIEW dbo.[v_song_info_by_release_year];
GO
CREATE VIEW dbo.[v_song_info_by_release_year] AS
SELECT
    [發行] AS [年分],
    COUNT(*) AS [歌曲數]
FROM dbo.[v_song_info]
WHERE [發行] IS NOT NULL
GROUP BY [發行];
GO
