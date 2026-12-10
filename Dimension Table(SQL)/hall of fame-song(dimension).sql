-- ==========================================================================
-- SQL Table and Data for hall of fame-song(dimension).xlsx
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================
IF OBJECT_ID(N'dbo.[hall_of_fame_song]', N'U') IS NOT NULL DROP TABLE dbo.[hall_of_fame_song];
GO
CREATE TABLE dbo.[hall_of_fame_song] (
    [no] INT,
    [singer] NVARCHAR(255),
    [song] NVARCHAR(255),
    [year] INT
);
GO

INSERT INTO dbo.[hall_of_fame_song] ([no], [singer], [song], [year]) VALUES
(1, N'周華健', N'愛相隨', 2017),
(2, N'周華健', N'心的方向', 2017),
(3, N'周華健', N'花旦', 2017),
(4, N'周華健', N'雨人', 2017),
(5, N'周華健', N'我們不哭', 2018),
(6, N'周華健', N'一起吃苦的幸福', 2018),
(7, N'周華健', N'潑墨', 2018),
(8, N'李宗盛', N'鬼迷心竅', 2019),
(9, N'Taylor Swift', N'ours', 2020),
(10, N'瘐澄慶', N'缺口', 2020),
(11, N'周杰倫', N'手寫的從前', 2020),
(12, N'周華健', N'寂寞的眼', 2021),
(13, N'周華健', N'有沒有一首歌會讓你想起我', 2021),
(14, N'周華健', N'潮', 2021),
(15, N'五月天', N'頑固', 2022),
(16, N'Ed Sheeran', N'shape of you', 2022),
(17, N'周華健', N'紅顏舊', 2023),
(18, N'五月天', N'乾杯', 2024),
(19, N'Alan Walker', N'all falls down', 2024),
(20, N'周華健', N'少年', 2024),
(21, N'五月天', N'你不是真正的快樂', 2025),
(22, N'周華健', N'那女孩對我說', 2025),
(23, N'周華健', N'我把人生唱成一首給你的歌', 2025),
(24, N'五月天', N'我不願讓你一個人', 2026),
(25, N'周杰倫', N'夜曲', 2026),
(26, N'周杰倫', N'聽媽媽的話', 2026),
(27, N'周華健', N'花心', 2026),
(28, N'周華健', N'孤枕難眠', 2026),
(29, N'周華健', N'朋友', 2026),
(30, N'周華健', N'若不是因為你', 2026),
(31, N'周華健', N'I remember', 2026),
(32, N'周華健', N'傷心的歌', 2026),
(33, N'周華健', N'凡人歌', 2026),
(34, N'Justin Bieber', N'peaches', 2026),
(35, N'Justin Bieber', N'off my face', 2026),
(36, N'YOASOBI', N'もう少しだけ', 2026),
(37, N'周杰倫', N'退後', 2027);
GO
