-- ==========================================================================
-- SQL Table and Data for duo list(dimension).xlsx
-- Compatible with Microsoft SQL Server (T-SQL / SSMS)
-- ==========================================================================
IF OBJECT_ID(N'dbo.[duo_list]', N'U') IS NOT NULL DROP TABLE dbo.[duo_list];
GO
CREATE TABLE dbo.[duo_list] (
    [name] NVARCHAR(255),
    [duo] NVARCHAR(255),
    [score] INT,
    [country] NVARCHAR(100),
    [language] NVARCHAR(100),
    [gerne] NVARCHAR(100),
    [group] NVARCHAR(100)
);
GO

INSERT INTO dbo.[duo_list] ([name], [duo], [score], [country], [language], [gerne], [group]) VALUES
(N'Ariana Grande', N'Ariana Grande&Justin Bieber', 82, N'Mix', N'English', N'Pop', N'single'),
(N'Justin Bieber', N'Ariana Grande&Justin Bieber', 82, N'Mix', N'English', N'Pop', N'single'),
(N'Camila Cabello', N'Camila Cabello/Ed Sheeran', 76, N'Mix', N'English', N'Pop', N'single'),
(N'Ed Sheeran', N'Camila Cabello/Ed Sheeran', 76, N'Mix', N'English', N'Pop', N'single'),
(N'Bruno Mars', N'Cardi B&Bruno Mars', 77, N'US', N'English', N'Pop', N'single'),
(N'Cardi B', N'Cardi B&Bruno Mars', 77, N'US', N'English', N'Pop', N'single'),
(N'Chainsmokers', N'Chainsmokers/Coldplay', 78, N'Mix', N'English', N'Pop', N'single'),
(N'Coldplay', N'Chainsmokers/Coldplay', 78, N'Mix', N'English', N'Pop', N'single'),
(N'Ed Sheeran', N'Ed Sheeran/Elton John', 81, N'England', N'English', N'Pop', N'single'),
(N'Elton John', N'Ed Sheeran/Elton John', 81, N'England', N'English', N'Pop', N'single'),
(N'Ed Sheeran', N'Ed Sheeran/Taylor Swift', 83, N'Mix', N'English', N'Pop', N'single'),
(N'Taylor Swift', N'Ed Sheeran/Taylor Swift', 83, N'Mix', N'English', N'Pop', N'single'),
(N'Haley Bennett', N'Hugh Grant/Haley Bennett', 75, N'Mix', N'English', N'Pop', N'single'),
(N'Hugh Grant', N'Hugh Grant/Haley Bennett', 75, N'Mix', N'English', N'Pop', N'single'),
(N'Kygo', N'Kygo/Selena Gomez', 78, N'Mix', N'English', N'Pop', N'single'),
(N'Selena Gomez', N'Kygo/Selena Gomez', 78, N'Mix', N'English', N'Pop', N'single'),
(N'Bruno Mars', N'Lady Gaga&Bruno Mars', 83, N'US', N'English', N'Pop', N'single'),
(N'Lady Gaga', N'Lady Gaga&Bruno Mars', 83, N'US', N'English', N'Pop', N'single'),
(N'Leroy Schchez', N'Leroy Schchez&Shoshana Bean', 70, N'Mix', N'English', N'Pop', N'single'),
(N'Shoshana Bean', N'Leroy Schchez&Shoshana Bean', 70, N'Mix', N'English', N'Pop', N'single'),
(N'Liam Payne', N'Liam Payne/Rita Ora', 73, N'England', N'English', N'Pop', N'single'),
(N'Rita Ora', N'Liam Payne/Rita Ora', 73, N'England', N'English', N'Pop', N'single'),
(N'Mena Massound', N'Mena Massound&Naomi Scott', 72, N'Mix', N'English', N'Pop', N'single'),
(N'Naomi Scott', N'Mena Massound&Naomi Scott', 72, N'Mix', N'English', N'Pop', N'single'),
(N'Macloud', N'Miksu/Macloud', 73, N'Germany', N'German', N'Pop', N'single'),
(N'Miksu', N'Miksu/Macloud', 73, N'Germany', N'German', N'Pop', N'single'),
(N'Camila Cabello', N'Shawn Mendes/Camila Cabello', 74, N'Mix', N'English', N'Pop', N'single'),
(N'Shawn Mendes', N'Shawn Mendes/Camila Cabello', 74, N'Mix', N'English', N'Pop', N'single'),
(N'Justin Timberlake', N'SZA&Justin Timberlake', 78, N'US', N'English', N'Pop', N'single'),
(N'SZA', N'SZA&Justin Timberlake', 78, N'US', N'English', N'Pop', N'single'),
(N'Taylor Swift', N'ZAYN/Taylor Swift', 80, N'Mix', N'English', N'Pop', N'single'),
(N'ZAYN', N'ZAYN/Taylor Swift', 80, N'Mix', N'English', N'Pop', N'single'),
(N'ZAYN', N'ZAYN/Zharia Ward', 75, N'Mix', N'English', N'Pop', N'single'),
(N'Zharia Ward', N'ZAYN/Zharia Ward', 75, N'Mix', N'English', N'Pop', N'single'),
(N'Alessia Cara', N'Zedd/Alessia Cara', 76, N'Mix', N'English', N'Pop', N'single'),
(N'Zedd', N'Zedd/Alessia Cara', 76, N'Mix', N'English', N'Pop', N'single'),
(N'五月天', N'五月天/田馥甄', 83, N'Taiwan', N'Chinese', N'Pop', N'single'),
(N'田馥甄', N'五月天/田馥甄', 83, N'Taiwan', N'Chinese', N'Pop', N'single'),
(N'周華健', N'周華健&齊豫', 90, N'Taiwan', N'Chinese', N'Pop', N'single'),
(N'齊豫', N'周華健&齊豫', 90, N'Taiwan', N'Chinese', N'Pop', N'single'),
(N'王子異', N'金晨/王子異', 73, N'China', N'Chinese', N'Pop', N'single'),
(N'金晨', N'金晨/王子異', 73, N'China', N'Chinese', N'Pop', N'single'),
(N'范瑋琪', N'范瑋琪/彭佳慧', 78, N'Taiwan', N'Chinese', N'Pop', N'single'),
(N'彭佳慧', N'范瑋琪/彭佳慧', 78, N'Taiwan', N'Chinese', N'Pop', N'single'),
(N'韋禮安', N'郭靜/韋禮安', 77, N'Taiwan', N'Chinese', N'Pop', N'single'),
(N'郭靜', N'郭靜/韋禮安', 77, N'Taiwan', N'Chinese', N'Pop', N'single'),
(N'黃明志', N'黃明志/鄧紫棋', 75, N'Mix', N'Chinese', N'Pop', N'single'),
(N'鄧紫棋', N'黃明志/鄧紫棋', 75, N'Mix', N'Chinese', N'Pop', N'single'),
(N'余楓', N'楊凱琳/余楓', 68, N'Taiwan', N'Chinese', N'Pop', N'single'),
(N'楊凱琳', N'楊凱琳/余楓', 68, N'Taiwan', N'Chinese', N'Pop', N'single'),
(N'周興哲', N'鄧紫棋/周興哲', 80, N'Mix', N'Chinese', N'Pop', N'single'),
(N'鄧紫棋', N'鄧紫棋/周興哲', 80, N'Mix', N'Chinese', N'Pop', N'single'),
(N'Zac Efron', N'Zac Efron&Vanessa Hudgens', 74, N'US', N'English', N'Pop', N'single'),
(N'Vanessa Hudgens', N'Zac Efron&Vanessa Hudgens', 74, N'US', N'English', N'Pop', N'single');
GO
