-- ==========================================================================
-- SQL Table and Data for singer score advancement(dimension).xlsx
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================
IF OBJECT_ID(N'dbo.[singer_score_advancement]', N'U') IS NOT NULL DROP TABLE dbo.[singer_score_advancement];
GO
CREATE TABLE dbo.[singer_score_advancement] (
    [score] INT,
    [advancement_condition] FLOAT
);
GO

INSERT INTO dbo.[singer_score_advancement] ([score], [advancement_condition]) VALUES
(60, 10),
(61, 20),
(62, 30),
(63, 40),
(64, 50),
(65, 60),
(66, 70),
(67, 80),
(68, 90),
(69, 100),
(70, 100),
(71, 200),
(72, 300),
(73, 400),
(74, 500),
(75, 600),
(76, 700),
(77, 800),
(78, 900),
(79, 1000),
(80, 1000),
(81, 2000),
(82, 3000),
(83, 4000),
(84, 5000),
(85, 6000),
(86, 7000),
(87, 8000),
(88, 9000),
(89, 10000),
(90, 10000),
(91, 20000),
(92, 30000),
(93, 40000),
(94, 50000),
(95, 60000),
(96, 70000),
(97, 80000),
(98, 90000),
(99, 100000);
GO
