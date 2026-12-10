-- ==========================================================================
-- SQL Table and Data for special award(dimension).xlsx
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================
IF OBJECT_ID(N'dbo.[special_award]', N'U') IS NOT NULL DROP TABLE dbo.[special_award];
GO
CREATE TABLE dbo.[special_award] (
    [item] NVARCHAR(100),
    [year] INT,
    [name] NVARCHAR(255),
    [award] NVARCHAR(255)
);
GO

INSERT INTO dbo.[special_award] ([item], [year], [name], [award]) VALUES
(N'歌曲', 2012, N'周華健', N'寡婦村傳奇'),
(N'歌手', 2014, N'Taylor Swift', NULL),
(N'歌手', 2014, N'五月天', NULL),
(N'歌曲', 2014, N'Taylor Swift', N'blank space'),
(N'歌曲', 2014, N'五月天', N'你不是真正的快樂'),
(N'歌曲', 2014, N'周華健', N'雨人'),
(N'歌手', 2015, N'胡夏', NULL),
(N'歌手', 2015, N'瘐澄慶', NULL),
(N'歌曲', 2015, N'李聖傑', N'你們要快樂'),
(N'歌曲', 2015, N'胡夏', N'那些年'),
(N'歌曲', 2015, N'瘐澄慶', N'缺口'),
(N'歌曲', 2016, N'周杰倫', N'退後'),
(N'歌手', 2018, N'吳萼洋', NULL),
(N'歌手', 2018, N'柯文哲', NULL),
(N'歌曲', 2018, N'丁守中', N'台北的未來在手中'),
(N'歌曲', 2018, N'吳萼洋', N'愛江山更愛美人'),
(N'歌曲', 2018, N'柯文哲', N'Do things right');
GO
