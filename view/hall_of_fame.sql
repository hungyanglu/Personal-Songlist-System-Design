-- ==========================================================================
-- Hall of Fame Views (名人堂與候選資格)
-- Built from dimension tables (hall_of_fame_singer, hall_of_fame_song, award_list, song_list)
-- and views (v_historical_singer_ranking, v_historical_song_ranking, v_step_score_table).
-- Compatible with Microsoft SQL Server (T-SQL)
-- ==========================================================================

-- 1. Official Hall of Fame Singers View (名人堂歌手)
IF OBJECT_ID(N'dbo.[v_hall_of_fame_singer]', N'V') IS NOT NULL DROP VIEW dbo.[v_hall_of_fame_singer];
GO
CREATE VIEW dbo.[v_hall_of_fame_singer] AS
SELECT
    hfs.[no] AS [編號],
    hfs.[singer] AS [歌手],
    hsr.[國家],
    hsr.[語言],
    hsr.[獎懲],
    hsr.[影響力],
    hsr.[首次入選年] AS [年],
    hsr.[首次入選月] AS [月],
    hfs.[year] AS [入選年分]
FROM dbo.[hall_of_fame_singer] hfs
LEFT JOIN dbo.[v_historical_singer_ranking] hsr
    ON hsr.[horizon_id] = 1
    AND hsr.[歌手] = hfs.[singer];
GO

-- 2. Official Hall of Fame Songs View (名人堂歌曲)
IF OBJECT_ID(N'dbo.[v_hall_of_fame_song]', N'V') IS NOT NULL DROP VIEW dbo.[v_hall_of_fame_song];
GO
CREATE VIEW dbo.[v_hall_of_fame_song] AS
WITH song_c80 AS (
    SELECT
        [singer],
        [song],
        COUNT(*) AS [c80_count]
    FROM dbo.[v_step_score_table]
    WHERE ([feeling] >= 80 AND [original_score] >= 80)
       OR NULLIF(TRIM([label]), N'') = N'月'
    GROUP BY [singer], [song]
)
SELECT
    hfsg.[no] AS [編號],
    hfsg.[singer] AS [歌手],
    hfsg.[song] AS [歌曲],
    hsg.[年分],
    hsg.[月份],
    COALESCE(sc.[c80_count], 0) AS [次數],
    hsg.[總分],
    hfsg.[year] AS [入選年分],
    hfsg.[year] + 10 AS [期限],
    hsg.[累積積分] AS [積分],
    hsg.[名次] AS [排名]
FROM dbo.[hall_of_fame_song] hfsg
LEFT JOIN dbo.[v_historical_song_ranking] hsg
    ON hsg.[horizon_id] = 1
    AND hsg.[歌手] = hfsg.[singer]
    AND hsg.[歌曲] = hfsg.[song]
LEFT JOIN song_c80 sc
    ON sc.[singer] = hfsg.[singer]
    AND sc.[song] = hfsg.[song];
GO

-- 3. Hall of Fame Song by Cohort (梯次分布)
IF OBJECT_ID(N'dbo.[v_hall_of_fame_song_by_cohort]', N'V') IS NOT NULL DROP VIEW dbo.[v_hall_of_fame_song_by_cohort];
GO
CREATE VIEW dbo.[v_hall_of_fame_song_by_cohort] AS
SELECT
    [年分] AS [梯次],
    COUNT(*) AS [數量]
FROM dbo.[v_hall_of_fame_song]
WHERE [年分] IS NOT NULL
GROUP BY [年分];
GO

-- 4. Hall of Fame Song by Inducted Year (入選年分分布)
IF OBJECT_ID(N'dbo.[v_hall_of_fame_song_by_year]', N'V') IS NOT NULL DROP VIEW dbo.[v_hall_of_fame_song_by_year];
GO
CREATE VIEW dbo.[v_hall_of_fame_song_by_year] AS
SELECT
    [入選年分] AS [年分],
    COUNT(*) AS [數量]
FROM dbo.[v_hall_of_fame_song]
WHERE [入選年分] IS NOT NULL
GROUP BY [入選年分];
GO

-- 5. Qualifiers View for Singers (名人堂歌手資格候選名單)
IF OBJECT_ID(N'dbo.[v_hall_of_fame_singer_qualifiers]', N'V') IS NOT NULL DROP VIEW dbo.[v_hall_of_fame_singer_qualifiers];
GO
CREATE VIEW dbo.[v_hall_of_fame_singer_qualifiers] AS
WITH mvp_stats AS (
    SELECT
        [name] AS [singer],
        COUNT(*) AS [mvp_noms],
        SUM(CASE WHEN [award] = N'V' THEN 1 ELSE 0 END) AS [mvp_wins]
    FROM dbo.[award_list]
    WHERE [item] = N'MVP'
    GROUP BY [name]
),
hof_song_cnt AS (
    SELECT
        [singer],
        COUNT(*) AS [hof_song_count]
    FROM dbo.[hall_of_fame_song]
    GROUP BY [singer]
),
base AS (
    SELECT
        hsr.[歌手],
        hsr.[國家],
        hsr.[語言],
        hsr.[首次入選年] AS [首次年],
        hsr.[首次入選月] AS [首次月],
        (2026 - hsr.[首次入選年]) * 12 + (10 - hsr.[首次入選月]) + 1 AS [登場月數],
        hsr.[影響力],
        hsr.[獎懲],
        COALESCE(ms.[mvp_noms], 0) AS [MVP入圍次數],
        COALESCE(ms.[mvp_wins], 0) AS [MVP得獎次數],
        CASE
            WHEN COALESCE(ms.[mvp_wins], 0) > 0 AND COALESCE(ms.[mvp_noms], 0) >= 5 THEN N'Y'
            WHEN COALESCE(ms.[mvp_wins], 0) = 0 AND COALESCE(ms.[mvp_noms], 0) >= 7 THEN N'Y'
            ELSE N'N'
        END AS [符合高級條件1(得獎>0則入圍>=5,否則入圍>=7)],
        COALESCE(hsc.[hof_song_count], 0) AS [名人堂歌曲數],
        CASE WHEN COALESCE(hsc.[hof_song_count], 0) >= 1 THEN N'Y' ELSE N'N' END AS [符合高級條件2(名下有名人堂歌曲)],
        CASE WHEN hfs.[singer] IS NOT NULL THEN N'Y' ELSE N'N' END AS [是否列入官方名人堂]
    FROM dbo.[v_historical_singer_ranking] hsr
    LEFT JOIN mvp_stats ms ON ms.[singer] = hsr.[歌手]
    LEFT JOIN hof_song_cnt hsc ON hsc.[singer] = hsr.[歌手]
    LEFT JOIN dbo.[hall_of_fame_singer] hfs ON hfs.[singer] = hsr.[歌手]
    WHERE hsr.[horizon_id] = 1
      AND ((2026 - hsr.[首次入選年]) * 12 + (10 - hsr.[首次入選月]) + 1) >= 60
      AND (
          (hsr.[獎懲] > 20 AND hsr.[影響力] > 200)
          OR hfs.[singer] IS NOT NULL
      )
)
SELECT
    [歌手],
    [國家],
    [語言],
    [首次年],
    [首次月],
    [登場月數],
    [影響力],
    [獎懲],
    [MVP入圍次數],
    [MVP得獎次數],
    [符合高級條件1(得獎>0則入圍>=5,否則入圍>=7)],
    [名人堂歌曲數],
    [符合高級條件2(名下有名人堂歌曲)],
    [是否列入官方名人堂]
FROM base;
GO

-- 6. Qualifiers View for Songs (名人堂歌曲資格候選名單)
IF OBJECT_ID(N'dbo.[v_hall_of_fame_song_qualifiers]', N'V') IS NOT NULL DROP VIEW dbo.[v_hall_of_fame_song_qualifiers];
GO
CREATE VIEW dbo.[v_hall_of_fame_song_qualifiers] AS
WITH song_c80 AS (
    SELECT
        [singer],
        [song],
        COUNT(*) AS [c80]
    FROM dbo.[v_step_score_table]
    WHERE ([feeling] >= 80 AND [original_score] >= 80)
       OR NULLIF(TRIM([label]), N'') = N'月'
    GROUP BY [singer], [song]
),
max_hof_rank AS (
    SELECT MAX(hsg_sub.[名次]) AS [max_rank]
    FROM dbo.[v_historical_song_ranking] hsg_sub
    INNER JOIN dbo.[hall_of_fame_song] hfs_sub
        ON hfs_sub.[singer] = hsg_sub.[歌手]
        AND hfs_sub.[song] = hsg_sub.[歌曲]
    WHERE hsg_sub.[horizon_id] = 1
),
base AS (
    SELECT
        hsg.[名次] AS [排名],
        hsg.[歌手],
        hsg.[歌曲],
        hsg.[語言],
        hsg.[年分] AS [首次年],
        hsg.[月份] AS [首次月],
        hsg.[年分] + 15 AS [入選期限年],
        hsg.[累積積分],
        COALESCE(sc.[c80], 0) AS [80分或月度次數],
        CASE WHEN COALESCE(sc.[c80], 0) >= 5 THEN N'Y' ELSE N'N' END AS [高級條件1(次數>=5)],
        CASE
            WHEN (hsg.[年分] + 15) > 2026 THEN N'Y'
            WHEN (hsg.[年分] + 15) <= 2026 AND hsg.[名次] <= (SELECT [max_rank] FROM max_hof_rank) THEN N'Y'
            ELSE N'N'
        END AS [高級條件2(登場<=180月且排名<=入選排名)],
        CASE WHEN hfsg.[song] IS NOT NULL THEN N'Y' ELSE N'N' END AS [是否列入官方名人堂]
    FROM dbo.[v_historical_song_ranking] hsg
    LEFT JOIN song_c80 sc
        ON sc.[singer] = hsg.[歌手]
        AND sc.[song] = hsg.[歌曲]
    LEFT JOIN dbo.[hall_of_fame_song] hfsg
        ON hfsg.[singer] = hsg.[歌手]
        AND hfsg.[song] = hsg.[歌曲]
    WHERE hsg.[horizon_id] = 1
      AND ((2026 - hsg.[年分]) * 12 + (10 - hsg.[月份]) + 1) >= 60
      AND hsg.[累積積分] > 40
)
SELECT
    [排名],
    [歌手],
    [歌曲],
    [語言],
    [首次年],
    [首次月],
    [入選期限年],
    [累積積分],
    [80分或月度次數],
    [高級條件1(次數>=5)],
    [高級條件2(登場<=180月且排名<=入選排名)],
    CASE
        WHEN [高級條件1(次數>=5)] = N'N'
         AND [高級條件2(登場<=180月且排名<=入選排名)] = N'N'
         AND [是否列入官方名人堂] = N'N' THEN N'Y'
        ELSE N'N'
    END AS [是否重計年分],
    [是否列入官方名人堂]
FROM base;
GO
