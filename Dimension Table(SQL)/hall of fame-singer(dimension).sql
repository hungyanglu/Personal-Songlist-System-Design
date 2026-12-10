-- ==========================================================================
-- SQL Table and Data for hall of fame-singer(dimension).xlsx
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================
IF OBJECT_ID(N'dbo.[hall_of_fame_singer]', N'U') IS NOT NULL DROP TABLE dbo.[hall_of_fame_singer];
GO
CREATE TABLE dbo.[hall_of_fame_singer] (
    [no] INT,
    [singer] NVARCHAR(255),
    [year] INT
);
GO

INSERT INTO dbo.[hall_of_fame_singer] ([no], [singer], [year]) VALUES
(1, N'周華健', 2023),
(2, N'周杰倫', 2025),
(3, N'Taylor Swift', 2028);
GO
