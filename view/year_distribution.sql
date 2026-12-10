-- ==========================================================================
-- Year Distribution Views (年分分布 - year_distribution.sql)
-- Reproduces the exact logic, structure, and formulas of [year_distribution.xlsx] (年分分布 sheet):
--
-- 1. 歌次語言分布與百分比 (Table 1 & Table 3, Rows 1-38 & 21-38, Cols A-L):
--    - Source: dbo.[v_step_score_table] (逐步積分表)
--    - Filter: [label] IS NULL OR [label] = '' OR [label] = N'月'
--    - Columns: 年分, English, Chinese, Spanish, Japanese, German, French, Portuguese, Italian, Dutch, Others, Total
--    - Percentages: English_Pct, Chinese_Pct, ..., Others_Pct, Total_Pct
--
-- 2. 歌曲語言分布與百分比 (Table 2 & Table 4, Rows 1-38 & 21-38, Cols N-Y):
--    - Source: dbo.[v_annual_song_ranking] (逐年排名 - 歌曲排名)
--    - Grouped by [歌曲年分]
--    - Columns: 年分, English, Chinese, Spanish, Japanese, German, French, Portuguese, Italian, Dutch, Others, Total
--    - Percentages: English_Pct, Chinese_Pct, ..., Others_Pct, Total_Pct
--
-- 3. 歌手語言分布與百分比 (Table 5 & Table 7, Rows 40-58 & 60-77, Cols A-K):
--    - Source: dbo.[v_annual_singer_ranking] (逐年排名 - 歌手排名)
--    - Grouped by [年分]
--    - Columns: 年分, English, Chinese, Spanish, Japanese, German, French, Portuguese, Italian, Dutch, Total
--    - Percentages: English_Pct, Chinese_Pct, ..., Dutch_Pct, Total_Pct
--
-- 4. 歌手國家分布與百分比 (Table 6 & Table 8, Rows 40-58 & 60-77, Cols N-AC):
--    - Source: dbo.[v_annual_singer_ranking] (逐年排名 - 歌手排名)
--    - Grouped by [年分]
--    - Columns: 年分, US, Taiwan, England, China, Germany, Japan, Canada, Australia, Colombia, Sweden, France, Portugal, Netherland, Others, Total
--    - Percentages: US_Pct, Taiwan_Pct, ..., Netherland_Pct, Others_Pct, Total_Pct
--
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

USE [Songlist];
GO

-- --------------------------------------------------------------------------
-- 1. 歌次語言分布與百分比 (v_year_dist_song_appearances_by_lang)
-- --------------------------------------------------------------------------
IF OBJECT_ID(N'dbo.[v_year_dist_song_appearances_by_lang]', N'V') IS NOT NULL 
    DROP VIEW dbo.[v_year_dist_song_appearances_by_lang];
GO

CREATE VIEW dbo.[v_year_dist_song_appearances_by_lang] AS
WITH year_spine AS (
    SELECT 2011 AS [年分] UNION ALL SELECT 2012 UNION ALL SELECT 2013 UNION ALL SELECT 2014 UNION ALL
    SELECT 2015 UNION ALL SELECT 2016 UNION ALL SELECT 2017 UNION ALL SELECT 2018 UNION ALL
    SELECT 2019 UNION ALL SELECT 2020 UNION ALL SELECT 2021 UNION ALL SELECT 2022 UNION ALL
    SELECT 2023 UNION ALL SELECT 2024 UNION ALL SELECT 2025 UNION ALL SELECT 2026
),
base AS (
    SELECT
        [year] AS [年分],
        COALESCE(NULLIF(TRIM([language]), N''), N'Others') AS [lang]
    FROM dbo.[v_step_score_table]
    WHERE NULLIF(TRIM([label]), N'') IS NULL
       OR NULLIF(TRIM([label]), N'') = N'月'
),
agg AS (
    SELECT
        ys.[年分],
        COALESCE(SUM(CASE WHEN b.[lang] = N'English' THEN 1 ELSE 0 END), 0) AS [English],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Chinese' THEN 1 ELSE 0 END), 0) AS [Chinese],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Spanish' THEN 1 ELSE 0 END), 0) AS [Spanish],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Japanese' THEN 1 ELSE 0 END), 0) AS [Japanese],
        COALESCE(SUM(CASE WHEN b.[lang] = N'German' THEN 1 ELSE 0 END), 0) AS [German],
        COALESCE(SUM(CASE WHEN b.[lang] = N'French' THEN 1 ELSE 0 END), 0) AS [French],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Portuguese' THEN 1 ELSE 0 END), 0) AS [Portuguese],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Italian' THEN 1 ELSE 0 END), 0) AS [Italian],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Dutch' THEN 1 ELSE 0 END), 0) AS [Dutch],
        COALESCE(SUM(CASE WHEN b.[lang] NOT IN (N'English', N'Chinese', N'Spanish', N'Japanese', N'German', N'French', N'Portuguese', N'Italian', N'Dutch') THEN 1 ELSE 0 END), 0) AS [Others],
        COUNT(b.[lang]) AS [Total]
    FROM year_spine ys
    LEFT JOIN base b ON ys.[年分] = b.[年分]
    GROUP BY ys.[年分]
)
SELECT
    [年分],
    [English],
    [Chinese],
    [Spanish],
    [Japanese],
    [German],
    [French],
    [Portuguese],
    [Italian],
    [Dutch],
    [Others],
    [Total],
    CAST(ROUND([English] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [English_Pct],
    CAST(ROUND([Chinese] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Chinese_Pct],
    CAST(ROUND([Spanish] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Spanish_Pct],
    CAST(ROUND([Japanese] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Japanese_Pct],
    CAST(ROUND([German] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [German_Pct],
    CAST(ROUND([French] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [French_Pct],
    CAST(ROUND([Portuguese] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Portuguese_Pct],
    CAST(ROUND([Italian] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Italian_Pct],
    CAST(ROUND([Dutch] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Dutch_Pct],
    CAST(ROUND([Others] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Others_Pct],
    CAST(CASE WHEN [Total] > 0 THEN 1.0000 ELSE 0.0000 END AS DECIMAL(10, 4)) AS [Total_Pct]
FROM agg;
GO

-- --------------------------------------------------------------------------
-- 2. 歌曲語言分布與百分比 (v_year_dist_songs_by_lang)
-- --------------------------------------------------------------------------
IF OBJECT_ID(N'dbo.[v_year_dist_songs_by_lang]', N'V') IS NOT NULL 
    DROP VIEW dbo.[v_year_dist_songs_by_lang];
GO

CREATE VIEW dbo.[v_year_dist_songs_by_lang] AS
WITH year_spine AS (
    SELECT 2011 AS [年分] UNION ALL SELECT 2012 UNION ALL SELECT 2013 UNION ALL SELECT 2014 UNION ALL
    SELECT 2015 UNION ALL SELECT 2016 UNION ALL SELECT 2017 UNION ALL SELECT 2018 UNION ALL
    SELECT 2019 UNION ALL SELECT 2020 UNION ALL SELECT 2021 UNION ALL SELECT 2022 UNION ALL
    SELECT 2023 UNION ALL SELECT 2024 UNION ALL SELECT 2025 UNION ALL SELECT 2026
),
base AS (
    SELECT
        [歌曲年分] AS [年分],
        COALESCE(NULLIF(TRIM([歌曲語言]), N''), N'Others') AS [lang]
    FROM dbo.[v_annual_song_ranking]
),
agg AS (
    SELECT
        ys.[年分],
        COALESCE(SUM(CASE WHEN b.[lang] = N'English' THEN 1 ELSE 0 END), 0) AS [English],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Chinese' THEN 1 ELSE 0 END), 0) AS [Chinese],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Spanish' THEN 1 ELSE 0 END), 0) AS [Spanish],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Japanese' THEN 1 ELSE 0 END), 0) AS [Japanese],
        COALESCE(SUM(CASE WHEN b.[lang] = N'German' THEN 1 ELSE 0 END), 0) AS [German],
        COALESCE(SUM(CASE WHEN b.[lang] = N'French' THEN 1 ELSE 0 END), 0) AS [French],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Portuguese' THEN 1 ELSE 0 END), 0) AS [Portuguese],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Italian' THEN 1 ELSE 0 END), 0) AS [Italian],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Dutch' THEN 1 ELSE 0 END), 0) AS [Dutch],
        COALESCE(SUM(CASE WHEN b.[lang] NOT IN (N'English', N'Chinese', N'Spanish', N'Japanese', N'German', N'French', N'Portuguese', N'Italian', N'Dutch') THEN 1 ELSE 0 END), 0) AS [Others],
        COUNT(b.[lang]) AS [Total]
    FROM year_spine ys
    LEFT JOIN base b ON ys.[年分] = b.[年分]
    GROUP BY ys.[年分]
)
SELECT
    [年分],
    [English],
    [Chinese],
    [Spanish],
    [Japanese],
    [German],
    [French],
    [Portuguese],
    [Italian],
    [Dutch],
    [Others],
    [Total],
    CAST(ROUND([English] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [English_Pct],
    CAST(ROUND([Chinese] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Chinese_Pct],
    CAST(ROUND([Spanish] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Spanish_Pct],
    CAST(ROUND([Japanese] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Japanese_Pct],
    CAST(ROUND([German] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [German_Pct],
    CAST(ROUND([French] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [French_Pct],
    CAST(ROUND([Portuguese] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Portuguese_Pct],
    CAST(ROUND([Italian] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Italian_Pct],
    CAST(ROUND([Dutch] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Dutch_Pct],
    CAST(ROUND([Others] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Others_Pct],
    CAST(CASE WHEN [Total] > 0 THEN 1.0000 ELSE 0.0000 END AS DECIMAL(10, 4)) AS [Total_Pct]
FROM agg;
GO

-- --------------------------------------------------------------------------
-- 3. 歌手語言分布與百分比 (v_year_dist_singers_by_lang)
-- --------------------------------------------------------------------------
IF OBJECT_ID(N'dbo.[v_year_dist_singers_by_lang]', N'V') IS NOT NULL 
    DROP VIEW dbo.[v_year_dist_singers_by_lang];
GO

CREATE VIEW dbo.[v_year_dist_singers_by_lang] AS
WITH year_spine AS (
    SELECT 2011 AS [年分] UNION ALL SELECT 2012 UNION ALL SELECT 2013 UNION ALL SELECT 2014 UNION ALL
    SELECT 2015 UNION ALL SELECT 2016 UNION ALL SELECT 2017 UNION ALL SELECT 2018 UNION ALL
    SELECT 2019 UNION ALL SELECT 2020 UNION ALL SELECT 2021 UNION ALL SELECT 2022 UNION ALL
    SELECT 2023 UNION ALL SELECT 2024 UNION ALL SELECT 2025 UNION ALL SELECT 2026
),
base AS (
    SELECT
        [年分],
        COALESCE(NULLIF(TRIM([語言]), N''), N'Others') AS [lang]
    FROM dbo.[v_annual_singer_ranking]
),
agg AS (
    SELECT
        ys.[年分],
        COALESCE(SUM(CASE WHEN b.[lang] = N'English' THEN 1 ELSE 0 END), 0) AS [English],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Chinese' THEN 1 ELSE 0 END), 0) AS [Chinese],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Spanish' THEN 1 ELSE 0 END), 0) AS [Spanish],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Japanese' THEN 1 ELSE 0 END), 0) AS [Japanese],
        COALESCE(SUM(CASE WHEN b.[lang] = N'German' THEN 1 ELSE 0 END), 0) AS [German],
        COALESCE(SUM(CASE WHEN b.[lang] = N'French' THEN 1 ELSE 0 END), 0) AS [French],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Portuguese' THEN 1 ELSE 0 END), 0) AS [Portuguese],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Italian' THEN 1 ELSE 0 END), 0) AS [Italian],
        COALESCE(SUM(CASE WHEN b.[lang] = N'Dutch' THEN 1 ELSE 0 END), 0) AS [Dutch],
        COALESCE(SUM(CASE WHEN b.[lang] NOT IN (N'English', N'Chinese', N'Spanish', N'Japanese', N'German', N'French', N'Portuguese', N'Italian', N'Dutch') THEN 1 ELSE 0 END), 0) AS [Others],
        COUNT(b.[lang]) AS [Total]
    FROM year_spine ys
    LEFT JOIN base b ON ys.[年分] = b.[年分]
    GROUP BY ys.[年分]
)
SELECT
    [年分],
    [English],
    [Chinese],
    [Spanish],
    [Japanese],
    [German],
    [French],
    [Portuguese],
    [Italian],
    [Dutch],
    [Others],
    [Total],
    CAST(ROUND([English] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [English_Pct],
    CAST(ROUND([Chinese] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Chinese_Pct],
    CAST(ROUND([Spanish] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Spanish_Pct],
    CAST(ROUND([Japanese] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Japanese_Pct],
    CAST(ROUND([German] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [German_Pct],
    CAST(ROUND([French] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [French_Pct],
    CAST(ROUND([Portuguese] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Portuguese_Pct],
    CAST(ROUND([Italian] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Italian_Pct],
    CAST(ROUND([Dutch] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Dutch_Pct],
    CAST(ROUND([Others] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Others_Pct],
    CAST(CASE WHEN [Total] > 0 THEN 1.0000 ELSE 0.0000 END AS DECIMAL(10, 4)) AS [Total_Pct]
FROM agg;
GO

-- --------------------------------------------------------------------------
-- 4. 歌手國家分布與百分比 (v_year_dist_singers_by_country)
-- --------------------------------------------------------------------------
IF OBJECT_ID(N'dbo.[v_year_dist_singers_by_country]', N'V') IS NOT NULL 
    DROP VIEW dbo.[v_year_dist_singers_by_country];
GO

CREATE VIEW dbo.[v_year_dist_singers_by_country] AS
WITH year_spine AS (
    SELECT 2011 AS [年分] UNION ALL SELECT 2012 UNION ALL SELECT 2013 UNION ALL SELECT 2014 UNION ALL
    SELECT 2015 UNION ALL SELECT 2016 UNION ALL SELECT 2017 UNION ALL SELECT 2018 UNION ALL
    SELECT 2019 UNION ALL SELECT 2020 UNION ALL SELECT 2021 UNION ALL SELECT 2022 UNION ALL
    SELECT 2023 UNION ALL SELECT 2024 UNION ALL SELECT 2025 UNION ALL SELECT 2026
),
base AS (
    SELECT
        [年分],
        COALESCE(NULLIF(TRIM([國家]), N''), N'Others') AS [country]
    FROM dbo.[v_annual_singer_ranking]
),
agg AS (
    SELECT
        ys.[年分],
        COALESCE(SUM(CASE WHEN b.[country] = N'US' THEN 1 ELSE 0 END), 0) AS [US],
        COALESCE(SUM(CASE WHEN b.[country] = N'Taiwan' THEN 1 ELSE 0 END), 0) AS [Taiwan],
        COALESCE(SUM(CASE WHEN b.[country] = N'England' THEN 1 ELSE 0 END), 0) AS [England],
        COALESCE(SUM(CASE WHEN b.[country] = N'China' THEN 1 ELSE 0 END), 0) AS [China],
        COALESCE(SUM(CASE WHEN b.[country] = N'Germany' THEN 1 ELSE 0 END), 0) AS [Germany],
        COALESCE(SUM(CASE WHEN b.[country] = N'Japan' THEN 1 ELSE 0 END), 0) AS [Japan],
        COALESCE(SUM(CASE WHEN b.[country] = N'Canada' THEN 1 ELSE 0 END), 0) AS [Canada],
        COALESCE(SUM(CASE WHEN b.[country] = N'Australia' THEN 1 ELSE 0 END), 0) AS [Australia],
        COALESCE(SUM(CASE WHEN b.[country] = N'Colombia' THEN 1 ELSE 0 END), 0) AS [Colombia],
        COALESCE(SUM(CASE WHEN b.[country] = N'Sweden' THEN 1 ELSE 0 END), 0) AS [Sweden],
        COALESCE(SUM(CASE WHEN b.[country] = N'France' THEN 1 ELSE 0 END), 0) AS [France],
        COALESCE(SUM(CASE WHEN b.[country] = N'Portugal' THEN 1 ELSE 0 END), 0) AS [Portugal],
        COALESCE(SUM(CASE WHEN b.[country] = N'Netherland' THEN 1 ELSE 0 END), 0) AS [Netherland],
        COALESCE(SUM(CASE WHEN b.[country] NOT IN (
            N'US', N'Taiwan', N'England', N'China', N'Germany', N'Japan', 
            N'Canada', N'Australia', N'Colombia', N'Sweden', N'France', 
            N'Portugal', N'Netherland'
        ) THEN 1 ELSE 0 END), 0) AS [Others],
        COUNT(b.[country]) AS [Total]
    FROM year_spine ys
    LEFT JOIN base b ON ys.[年分] = b.[年分]
    GROUP BY ys.[年分]
)
SELECT
    [年分],
    [US],
    [Taiwan],
    [England],
    [China],
    [Germany],
    [Japan],
    [Canada],
    [Australia],
    [Colombia],
    [Sweden],
    [France],
    [Portugal],
    [Netherland],
    [Others],
    [Total],
    CAST(ROUND([US] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [US_Pct],
    CAST(ROUND([Taiwan] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Taiwan_Pct],
    CAST(ROUND([England] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [England_Pct],
    CAST(ROUND([China] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [China_Pct],
    CAST(ROUND([Germany] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Germany_Pct],
    CAST(ROUND([Japan] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Japan_Pct],
    CAST(ROUND([Canada] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Canada_Pct],
    CAST(ROUND([Australia] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Australia_Pct],
    CAST(ROUND([Colombia] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Colombia_Pct],
    CAST(ROUND([Sweden] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Sweden_Pct],
    CAST(ROUND([France] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [France_Pct],
    CAST(ROUND([Portugal] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Portugal_Pct],
    CAST(ROUND([Netherland] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Netherland_Pct],
    CAST(ROUND([Others] * 1.0 / NULLIF([Total], 0), 4) AS DECIMAL(10, 4)) AS [Others_Pct],
    CAST(CASE WHEN [Total] > 0 THEN 1.0000 ELSE 0.0000 END AS DECIMAL(10, 4)) AS [Total_Pct]
FROM agg;
GO
