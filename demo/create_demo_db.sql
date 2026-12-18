/*
    Демо-база для Excel SQL Sync.
    Запуск:  sqlcmd -S "(localdb)\MSSQLLocalDB" -i create_demo_db.sql
    Скрипт можно запускать повторно: база пересоздаётся с исходными данными.
*/
SET NOCOUNT ON;
USE master;
GO

IF DB_ID(N'ExcelSqlSyncDemo') IS NOT NULL
BEGIN
    ALTER DATABASE ExcelSqlSyncDemo SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
    DROP DATABASE ExcelSqlSyncDemo;
END
GO

CREATE DATABASE ExcelSqlSyncDemo;
GO

USE ExcelSqlSyncDemo;
GO

CREATE TABLE dbo.Products
(
    Sku         nvarchar(20)   NOT NULL CONSTRAINT PK_Products PRIMARY KEY,
    Name        nvarchar(200)  NOT NULL,
    Category    nvarchar(100)  NULL,
    Price       decimal(10, 2) NOT NULL CONSTRAINT CK_Products_Price CHECK (Price >= 0),
    Quantity    int            NOT NULL CONSTRAINT DF_Products_Quantity DEFAULT (0),
    IsActive    bit            NOT NULL CONSTRAINT DF_Products_IsActive DEFAULT (1),
    UpdatedAt   date           NULL,
    -- Служебная колонка: показывает, что несопоставленные колонки не мешают синхронизации.
    CreatedAt   datetime2(0)   NOT NULL CONSTRAINT DF_Products_CreatedAt DEFAULT (SYSDATETIME())
);
GO

INSERT INTO dbo.Products (Sku, Name, Category, Price, Quantity, IsActive, UpdatedAt) VALUES
 (N'A-1001', N'Ноутбук 15.6"',            N'Компьютеры',  64990.00, 12, 1, '2026-11-01'),
 (N'A-1002', N'Мышь беспроводная',         N'Периферия',    1290.00, 150, 1, '2026-11-01'),
 (N'A-1003', N'Клавиатура механическая',   N'Периферия',    5490.00, 40, 1, '2026-11-01'),
 (N'A-1004', N'Монитор 27"',               N'Мониторы',    23990.00, 8, 1, '2026-11-01'),
 (N'A-1005', N'Веб-камера Full HD',        N'Периферия',    3290.00, 25, 1, '2026-11-01'),
 (N'A-1006', N'Кабель HDMI 2 м',           N'Аксессуары',    490.00, 300, 1, '2026-11-01'),
 -- Есть только в базе: в режиме «SQL → Excel» или двустороннем появится в файле.
 (N'B-2001', N'Сетевой фильтр',            N'Аксессуары',    990.00, 60, 1, '2026-11-15'),
 (N'B-2002', N'Подставка для ноутбука',    N'Аксессуары',   1890.00, 0, 0, '2026-11-15');
GO

DECLARE @n int = (SELECT COUNT(*) FROM dbo.Products);
PRINT N'База ExcelSqlSyncDemo создана, строк в dbo.Products: ' + CAST(@n AS nvarchar(10));
GO
