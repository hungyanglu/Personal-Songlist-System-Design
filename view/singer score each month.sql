-- ==========================================================================
-- Monthly Singer Score Tracking & Advancement Views (singer score each month.sql)
-- Pure CREATE VIEW implementation (no CREATE TABLE) derived from dimension tables:
--   1. dbo.[v_singer_score_manual_adjustment]: manual score adjustment events.
--   2. dbo.[v_singer_score_active_events]: exact multi-pass simulation over active
--      appearance and manual-adjustment months using dbo.[musik_original_grade],
--      dbo.[month_number], dbo.[singer_list], dbo.[duo_list], dbo.[label_reward_score],
--      and dbo.[singer_score_advancement].
--   3. dbo.[v_singer_score_monthly_details]: full monthly series per singer (70,587 rows).
--   4. dbo.[v_singer_score_each_month]: singer summary view (821 rows).
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================

-- Drop legacy tables if present from earlier table-based scripts
IF OBJECT_ID(N'dbo.[singer_score_manual_adjustment]', N'U') IS NOT NULL DROP TABLE dbo.[singer_score_manual_adjustment];
GO
IF OBJECT_ID(N'dbo.[singer_score_monthly]', N'U') IS NOT NULL DROP TABLE dbo.[singer_score_monthly];
GO

IF OBJECT_ID(N'dbo.[v_singer_score_manual_adjustment]', N'V') IS NOT NULL DROP VIEW dbo.[v_singer_score_manual_adjustment];
GO

CREATE VIEW dbo.[v_singer_score_manual_adjustment] AS
SELECT [singer], [month_number], [new_score]
FROM OPENJSON(N'[["郭靜",41.0,80],["Adam Lavine",42.0,82],["李聖傑",42.0,75],["韋禮安",42.0,73],["Ellie Goulding",43.0,81],["Flo Rida",43.0,73],["One Direction",44.0,83],["Sam Smith",44.0,75],["Taylor Swift",44.0,90],["朱俐靜",44.0,75],["楊丞琳",44.0,74],["范瑋琪",44.0,80],["Avril Lavigne",45.0,83],["Diddy",46.0,73],["Ne-yo",46.0,74],["Nelly",46.0,76],["林宥嘉",46.0,76],["梁文音",46.0,74],["蔡健雅",46.0,76],["蘇盈之",46.0,73],["Westlife",47.0,76],["林芯儀",47.0,72],["田馥甄",47.0,80],["Rihanna",49.0,76],["陳奕迅",49.0,82],["Eminem",51.0,76],["Jason Marz",52.0,77],["Passenger",53.0,76],["品冠",54.0,76],["Chainsmokers",56.0,77],["楊丞琳",56.0,76],["閻奕格",56.0,74],["Dan+Shay",57.0,76],["Flo Rida",57.0,81],["Ariana Grande",58.0,78],["Bruno Mars",58.0,83],["Charli XCX",58.0,73],["Christopher",58.0,76],["Craig David",58.0,75],["Jason Derulo",58.0,76],["Katy Perry",58.0,82],["Ed Sheeran",61.0,81],["Taylor Swift",61.0,85],["Bebe Rexha",63.0,72],["Bruno Mars",70.0,80],["Charlie Puth",70.0,72],["Marshmello",70.0,75],["周興哲",71.0,72],["Charlie Puth",73.0,78],["Bebe Rexha",74.0,74],["Alan Walker",78.0,76],["劉增曈",78.0,73],["鄧紫棋",78.0,78],["Ariana Grande",79.0,80],["Clean Bandit",82.0,73],["鄧紫棋",83.0,76],["Shawn Mendes",85.0,75],["鄧紫棋",85.0,78],["Charlie Puth",88.0,75],["五月天",90.0,83],["李榮浩",92.0,75],["鄧紫棋",92.0,80],["Louis Tomlinson",93.0,70],["Sam Smith",95.0,76],["Dua Lipa",96.0,74],["Jason Marz",96.0,78],["Sia",96.0,75],["五月天",97.0,85],["Charlie Puth",98.0,78],["Sia",98.0,77],["Anne-Marie",100.0,73],["Bruno Mars",102.0,83],["高爾宣",103.0,74],["Alexander 23",107.0,71],["Jeremy Zucker",107.0,74],["LANY",107.0,74],["Nick Jones",107.0,72],["周興哲",107.0,76],["Pink",108.0,71],["Diddy",109.0,74],["Westlife",113.0,77],["Pink",114.0,75],["鄧紫棋",115.0,78],["韋禮安",115.0,78],["Sebastian Yatra",117.0,72],["Shawn Mendes",119.0,74],["陳忻玥",120.0,72],["Harry Styles",123.0,72],["Stevie Wonder",123.0,76],["The Kid LAROI",123.0,71],["Avril Lavigne",124.0,80],["Avril Lavigne",125.0,83],["Taylor Swift",127.0,90],["李聖傑",127.0,76],["楊丞琳",135.0,77],["Sebastian Yatra",136.0,73],["墨謠",136.0,70],["墨謠",137.0,71],["Fujii Kaze",138.0,73],["鄧紫棋",139.0,80],["H1",140.0,70],["盧盧快閉嘴",140.0,67],["Anson Seabra",142.0,70],["Anson Seabra",143.0,71],["Anson Seabra",144.0,72],["Eminem",146.0,78],["派偉俊",147.0,66],["派偉俊",148.0,67],["派偉俊",149.0,68],["陳忻玥",155.0,73],["Damiano David",156.0,71],["陳忻玥",157.0,74],["Teddy Swims",158.0,71],["Nalya",165.0,68],["WIER",165.0,67]]')
WITH (
    [singer] NVARCHAR(255) N'$[0]',
    [month_number] DECIMAL(10, 1) N'$[1]',
    [new_score] INT N'$[2]'
);
GO

IF OBJECT_ID(N'dbo.[v_singer_score_active_events]', N'V') IS NOT NULL DROP VIEW dbo.[v_singer_score_active_events];
GO

CREATE VIEW dbo.[v_singer_score_active_events] AS
WITH duo_distinct AS (
    SELECT DISTINCT [duo], [score]
    FROM dbo.[duo_list]
),
raw_expanded AS (
    SELECT DISTINCT
        COALESCE(dl.[name], g.[singer]) AS [singer],
        mn.[number] AS [month_number]
    FROM dbo.[musik_original_grade] g
    JOIN dbo.[month_number] mn ON g.[year] = mn.[year] AND g.[month] = mn.[month]
    LEFT JOIN dbo.[duo_list] dl ON g.[singer] = dl.[duo]
),
singer_init AS (
    SELECT
        sl.[singer],
        sl.[score] AS [initial_score],
        MIN(re.[month_number]) AS [first_month]
    FROM dbo.[singer_list] sl
    JOIN raw_expanded re ON sl.[singer] = re.[singer]
    WHERE NOT EXISTS (SELECT 1 FROM duo_distinct d WHERE d.[duo] = sl.[singer])
    GROUP BY sl.[singer], sl.[score]
),
active_mn AS (
    SELECT re.[singer], re.[month_number]
    FROM raw_expanded re
    JOIN singer_init si ON si.[singer] = re.[singer] AND re.[month_number] >= si.[first_month]
    UNION
    SELECT adj.[singer], adj.[month_number]
    FROM dbo.[v_singer_score_manual_adjustment] adj
    JOIN singer_init si ON si.[singer] = adj.[singer] AND adj.[month_number] >= si.[first_month]
),
events_ep AS (
    SELECT
        am.[singer],
        am.[month_number],
        si.[initial_score],
        si.[first_month],
        CASE WHEN adj.[new_score] IS NOT NULL THEN 1 ELSE 0 END AS [is_manual],
        adj.[new_score] AS [manual_new_score],
        SUM(CASE WHEN adj.[new_score] IS NOT NULL THEN 1 ELSE 0 END) OVER (
            PARTITION BY am.[singer]
            ORDER BY am.[month_number]
            ROWS UNBOUNDED PRECEDING
        ) AS [epoch_id]
    FROM active_mn am
    JOIN singer_init si ON si.[singer] = am.[singer]
    LEFT JOIN dbo.[v_singer_score_manual_adjustment] adj
        ON adj.[singer] = am.[singer] AND adj.[month_number] = am.[month_number]
),
events_epoch_score AS (
    SELECT
        e.*,
        COALESCE(
            MAX(CASE WHEN e.[is_manual] = 1 THEN e.[manual_new_score] END) OVER (
                PARTITION BY e.[singer], e.[epoch_id]
            ),
            e.[initial_score]
        ) AS [epoch_score]
    FROM events_ep e
),
-- Relative scores read directly from converged intermediate table dbo.[step_score_python_normalization]
pn_rows AS (
    SELECT
        mn.[number] AS [month_number],
        g.[singer],
        g.[song],
        NULLIF(TRIM(g.[label]), N'') AS [label],
        ROW_NUMBER() OVER (
            PARTITION BY
                mn.[number],
                g.[singer] COLLATE Latin1_General_BIN2,
                COALESCE(g.[song], N'') COLLATE Latin1_General_BIN2,
                COALESCE(NULLIF(TRIM(g.[label]), N''), N'') COLLATE Latin1_General_BIN2
            ORDER BY g.[lyrics], g.[melody], g.[memory], g.[feeling]
        ) AS [key_seq]
    FROM dbo.[musik_original_grade] g
    JOIN dbo.[month_number] mn ON g.[year] = mn.[year] AND g.[month] = mn.[month]
),
pn_rel AS (
    SELECT
        r.[month_number],
        r.[singer],
        CASE
            WHEN r.[label] IS NOT NULL THEN COALESCE(lrs.[score], 0.0)
            ELSE COALESCE(pn.[projection_score], 0.0)
        END AS [rel_score]
    FROM pn_rows r
    LEFT JOIN dbo.[step_score_python_normalization] pn
        ON r.[month_number] = pn.[month_number]
        AND r.[key_seq] = pn.[key_seq]
        AND r.[singer] COLLATE Latin1_General_BIN2 = pn.[singer] COLLATE Latin1_General_BIN2
        AND COALESCE(r.[song], N'') COLLATE Latin1_General_BIN2 = COALESCE(pn.[song], N'') COLLATE Latin1_General_BIN2
        AND COALESCE(r.[label], N'') COLLATE Latin1_General_BIN2 = COALESCE(NULLIF(TRIM(pn.[label]), N''), N'') COLLATE Latin1_General_BIN2
    LEFT JOIN dbo.[label_reward_score] lrs ON lrs.[label] = r.[label]
),
p1_m_rel AS (
    SELECT
        COALESCE(dl.[name], r.[singer]) AS [singer],
        r.[month_number],
        ROUND(SUM(r.[rel_score]), 2) AS [m_rel]
    FROM pn_rel r
    LEFT JOIN dbo.[duo_list] dl ON dl.[duo] = r.[singer]
    GROUP BY COALESCE(dl.[name], r.[singer]), r.[month_number]
),
p1_acc AS (
    SELECT
        ees.*,
        COALESCE(mr.[m_rel], 0.0) AS [m_rel],
        ROUND(SUM(COALESCE(mr.[m_rel], 0.0)) OVER (
            PARTITION BY ees.[singer], ees.[epoch_id]
            ORDER BY ees.[month_number]
            ROWS UNBOUNDED PRECEDING
        ), 2) AS [acc1],
        ssa.[advancement_condition] AS [adv_cond1]
    FROM events_epoch_score ees
    LEFT JOIN p1_m_rel mr ON mr.[singer] = ees.[singer] AND mr.[month_number] = ees.[month_number]
    LEFT JOIN dbo.[singer_score_advancement] ssa ON ssa.[score] = ees.[epoch_score]
),
events_p1 AS (
    SELECT
        p1.*,
        MIN(CASE
            WHEN p1.[adv_cond1] IS NOT NULL AND p1.[acc1] >= p1.[adv_cond1] AND p1.[epoch_score] < 100
            THEN p1.[month_number]
        END) OVER (PARTITION BY p1.[singer], p1.[epoch_id]) AS [adv1_mn]
    FROM p1_acc p1
),
events_p1_score AS (
    SELECT
        e.*,
        CASE WHEN e.[adv1_mn] IS NOT NULL AND e.[month_number] > e.[adv1_mn] THEN 1 ELSE 0 END AS [adj1],
        CASE
            WHEN e.[epoch_score] + CASE WHEN e.[adv1_mn] IS NOT NULL AND e.[month_number] > e.[adv1_mn] THEN 1 ELSE 0 END > 100 THEN 100
            ELSE e.[epoch_score] + CASE WHEN e.[adv1_mn] IS NOT NULL AND e.[month_number] > e.[adv1_mn] THEN 1 ELSE 0 END
        END AS [final_score]
    FROM events_p1 e
),
p2_acc AS (
    SELECT
        eps.[singer],
        eps.[month_number],
        eps.[first_month],
        eps.[initial_score],
        eps.[is_manual],
        eps.[final_score] AS [singer_score],
        eps.[m_rel] AS [monthly_relative_score],
        ROUND(SUM(eps.[m_rel]) OVER (
            PARTITION BY eps.[singer], eps.[epoch_id], eps.[adj1]
            ORDER BY eps.[month_number]
            ROWS UNBOUNDED PRECEDING
        ), 2) AS [accumulated_relative_score],
        ssa.[advancement_condition]
    FROM events_p1_score eps
    LEFT JOIN dbo.[singer_score_advancement] ssa ON ssa.[score] = eps.[final_score]
)
SELECT
    [singer],
    [month_number],
    [first_month],
    [initial_score],
    [singer_score],
    [monthly_relative_score],
    [accumulated_relative_score],
    [advancement_condition],
    CASE
        WHEN [advancement_condition] IS NOT NULL
             AND [accumulated_relative_score] >= [advancement_condition]
             AND [singer_score] < 100
        THEN N'Yes'
        ELSE N'No'
    END AS [advanced_next_month],
    CASE WHEN [is_manual] = 1 THEN N'Yes' ELSE N'No' END AS [manually_changed]
FROM p2_acc;
GO

IF OBJECT_ID(N'dbo.[v_singer_score_monthly_details]', N'V') IS NOT NULL DROP VIEW dbo.[v_singer_score_monthly_details];
GO

CREATE VIEW dbo.[v_singer_score_monthly_details] AS
WITH duo_distinct AS (
    SELECT DISTINCT [duo] FROM dbo.[duo_list]
),
singer_init AS (
    SELECT
        ev.[singer],
        MIN(ev.[first_month]) AS [first_month],
        MIN(ev.[initial_score]) AS [initial_score]
    FROM dbo.[v_singer_score_active_events] ev
    GROUP BY ev.[singer]
),
grid AS (
    SELECT
        si.[singer],
        mn.[year],
        mn.[month],
        mn.[number] AS [month_number],
        si.[initial_score],
        ev.[singer_score] AS [ev_score],
        ev.[monthly_relative_score] AS [ev_m_rel],
        ev.[accumulated_relative_score] AS [ev_acc_rel],
        ev.[advanced_next_month] AS [ev_adv],
        ev.[manually_changed] AS [ev_manual],
        CASE
            WHEN ev.[singer] IS NOT NULL THEN
                RIGHT(N'000000000' + CAST(CAST(mn.[number] * 10 AS INT) AS NVARCHAR(10)), 10)
                + N'|' + RIGHT(N'000' + CAST(ev.[singer_score] AS NVARCHAR(5)), 4)
                + N'|' + CASE WHEN ev.[advanced_next_month] = N'Yes' THEN N'1' ELSE N'0' END
                + N'|' + CONVERT(NVARCHAR(30), CAST(ROUND(ev.[accumulated_relative_score], 2) AS DECIMAL(18, 2)))
            ELSE NULL
        END AS [ev_pack]
    FROM singer_init si
    JOIN dbo.[month_number] mn ON mn.[number] >= si.[first_month]
    LEFT JOIN dbo.[v_singer_score_active_events] ev
        ON ev.[singer] = si.[singer] AND ev.[month_number] = mn.[number]
),
carried AS (
    SELECT
        g.*,
        MAX(g.[ev_pack]) OVER (
            PARTITION BY g.[singer]
            ORDER BY g.[month_number]
            ROWS UNBOUNDED PRECEDING
        ) AS [latest_pack]
    FROM grid g
),
parsed AS (
    SELECT
        c.[singer],
        c.[year],
        c.[month],
        c.[month_number],
        c.[initial_score],
        c.[ev_score],
        c.[ev_m_rel],
        c.[ev_acc_rel],
        c.[ev_adv],
        c.[ev_manual],
        CAST(SUBSTRING(c.[latest_pack], 12, 4) AS INT) AS [pack_score],
        SUBSTRING(c.[latest_pack], 17, 1) AS [pack_adv],
        CAST(SUBSTRING(c.[latest_pack], 19, 30) AS FLOAT) AS [pack_acc]
    FROM carried c
),
computed AS (
    SELECT
        p.[singer] AS [Singer],
        p.[year] AS [Year],
        p.[month] AS [Month],
        p.[month_number] AS [Month Number],
        p.[initial_score] AS [Initial Score],
        CASE
            WHEN p.[ev_score] IS NOT NULL THEN p.[ev_score]
            WHEN p.[pack_adv] = N'1' AND p.[pack_score] < 100 THEN p.[pack_score] + 1
            ELSE p.[pack_score]
        END AS [Singer Score],
        COALESCE(p.[ev_m_rel], 0.0) AS [Monthly Relative Score],
        CASE
            WHEN p.[ev_acc_rel] IS NOT NULL THEN p.[ev_acc_rel]
            WHEN p.[pack_adv] = N'1' THEN 0.0
            ELSE p.[pack_acc]
        END AS [Accumulated Relative Score],
        COALESCE(p.[ev_adv], N'No') AS [Advanced Next Month],
        COALESCE(p.[ev_manual], N'No') AS [Manually Changed]
    FROM parsed p
)
SELECT
    cp.[Singer],
    cp.[Year],
    cp.[Month],
    cp.[Month Number],
    cp.[Initial Score],
    cp.[Singer Score],
    cp.[Monthly Relative Score],
    cp.[Accumulated Relative Score],
    ssa.[advancement_condition] AS [Advancement Condition],
    cp.[Advanced Next Month],
    cp.[Manually Changed]
FROM computed cp
LEFT JOIN dbo.[singer_score_advancement] ssa ON ssa.[score] = cp.[Singer Score];
GO

IF OBJECT_ID(N'dbo.[v_singer_score_each_month]', N'V') IS NOT NULL DROP VIEW dbo.[v_singer_score_each_month];
GO

CREATE VIEW dbo.[v_singer_score_each_month] AS
WITH latest_month AS (
    SELECT MAX([number]) AS [max_mn] FROM dbo.[month_number]
),
singer_agg AS (
    SELECT
        ev.[singer] AS [Singer],
        MIN(ev.[first_month]) AS [First Appearance],
        MIN(ev.[initial_score]) AS [Initial Score],
        MAX(CASE WHEN ev.[manually_changed] = N'Yes' THEN 1 ELSE 0 END) AS [has_manual],
        MAX(
            RIGHT(N'000000000' + CAST(CAST(ev.[month_number] * 10 AS INT) AS NVARCHAR(10)), 10)
            + N'|' + RIGHT(N'000' + CAST(ev.[singer_score] AS NVARCHAR(5)), 4)
            + N'|' + CASE WHEN ev.[advanced_next_month] = N'Yes' THEN N'1' ELSE N'0' END
        ) AS [last_pack]
    FROM dbo.[v_singer_score_active_events] ev
    GROUP BY ev.[singer]
),
singer_summary AS (
    SELECT
        sa.[Singer],
        sa.[First Appearance],
        sa.[Initial Score],
        sa.[has_manual],
        CAST(SUBSTRING(sa.[last_pack], 1, 10) AS DECIMAL(10, 1)) / 10.0 AS [last_ev_mn],
        CAST(SUBSTRING(sa.[last_pack], 12, 4) AS INT) AS [last_ev_score],
        SUBSTRING(sa.[last_pack], 17, 1) AS [last_ev_adv],
        lm.[max_mn]
    FROM singer_agg sa
    CROSS JOIN latest_month lm
)
SELECT
    ss.[Singer],
    sl.[country] AS [Country],
    sl.[language] AS [Language],
    sl.[gerne] AS [Gerne],
    sl.[group] AS [Group],
    ss.[First Appearance],
    ss.[Initial Score],
    CASE
        WHEN ss.[last_ev_mn] < ss.[max_mn] AND ss.[last_ev_adv] = N'1' AND ss.[last_ev_score] < 100
        THEN ss.[last_ev_score] + 1
        ELSE ss.[last_ev_score]
    END AS [Latest Score],
    (CASE
        WHEN ss.[last_ev_mn] < ss.[max_mn] AND ss.[last_ev_adv] = N'1' AND ss.[last_ev_score] < 100
        THEN ss.[last_ev_score] + 1
        ELSE ss.[last_ev_score]
    END) - ss.[Initial Score] AS [Total Advancement Points],
    CASE WHEN ss.[has_manual] = 1 THEN N'Yes' ELSE N'No' END AS [Manually Changed]
FROM singer_summary ss
JOIN dbo.[singer_list] sl ON sl.[singer] = ss.[Singer];
GO
