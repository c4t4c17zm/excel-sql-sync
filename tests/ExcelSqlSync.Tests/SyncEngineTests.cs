using ClosedXML.Excel;
using ExcelSqlSync.Core.Settings;
using ExcelSqlSync.Core.Sync;

namespace ExcelSqlSync.Tests;

[Collection("sql")]
public class SyncEngineTests : IClassFixture<SqlServerFixture>, IDisposable
{
    private readonly SqlServerFixture _db;
    private readonly string _dir = Path.Combine(Path.GetTempPath(), $"excelsqlsync-{Guid.NewGuid():N}");
    private string ExcelPath => Path.Combine(_dir, "data.xlsx");

    public SyncEngineTests(SqlServerFixture db)
    {
        _db = db;
        Directory.CreateDirectory(_dir);
    }

    public void Dispose() => Directory.Delete(_dir, recursive: true);

    private async Task ResetTableAsync()
    {
        await _db.ExecAsync("""
            DROP TABLE IF EXISTS dbo.Items;
            CREATE TABLE dbo.Items (
                Code nvarchar(20) NOT NULL PRIMARY KEY,
                Name nvarchar(50) NOT NULL,
                Price decimal(10,2) NOT NULL CHECK (Price >= 0),
                Qty int NULL);
            INSERT dbo.Items VALUES (N'A', N'Яблоко', 10.00, 1), (N'B', N'Банан', 20.00, 2), (N'S', N'Только в SQL', 5.00, NULL);
            """);
    }

    private void WriteExcel(params object?[][] rows)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Лист1");
        ws.Cell(1, 1).Value = "Код";
        ws.Cell(1, 2).Value = "Название";
        ws.Cell(1, 3).Value = "Цена";
        ws.Cell(1, 4).Value = "Кол-во";
        for (var r = 0; r < rows.Length; r++)
            for (var c = 0; c < rows[r].Length; c++)
                ws.Cell(r + 2, c + 1).Value = XLCellValue.FromObject(rows[r][c]);
        wb.SaveAs(ExcelPath);
    }

    private List<object?[]> ReadExcel()
    {
        using var wb = new XLWorkbook(ExcelPath);
        var ws = wb.Worksheet(1);
        return ws.RowsUsed().Skip(1)
            .Select(r => Enumerable.Range(1, 4).Select(c => (object?)r.Cell(c).Value.ToString()).ToArray())
            .ToList();
    }

    private SyncSettings Settings(SyncMode mode) => new()
    {
        ExcelFilePath = ExcelPath,
        ConnectionString = _db.ConnectionString,
        TableName = "dbo.Items",
        Mode = mode,
        Mappings =
        {
            new ColumnMapping { ExcelColumn = "Код", SqlColumn = "Code", IsKey = true },
            new ColumnMapping { ExcelColumn = "Название", SqlColumn = "Name" },
            new ColumnMapping { ExcelColumn = "Цена", SqlColumn = "Price" },
            new ColumnMapping { ExcelColumn = "Кол-во", SqlColumn = "Qty" }
        }
    };

    [SkippableFact]
    public async Task Excel_to_sql_inserts_new_and_updates_changed_rows_without_duplicates()
    {
        Skip.IfNot(_db.Available, $"Не задана переменная {SqlServerFixture.EnvVar}");
        await ResetTableAsync();
        WriteExcel(
            new object?[] { "A", "Яблоко", 10, 1 },        // без изменений
            new object?[] { "b", "Банан", 25, 2 },         // обновление (ключ в другом регистре)
            new object?[] { "C", "Вишня", "1 500,5", 3 }); // новая строка

        var result = await new SyncEngine().RunAsync(Settings(SyncMode.ExcelToSql));

        Assert.True(result.Success, result.FatalError);
        Assert.Equal(1, result.SqlInserted);
        Assert.Equal(1, result.SqlUpdated);
        Assert.Equal(1, result.Unchanged);
        Assert.Empty(result.Errors);
        Assert.Equal(25.00m, await _db.ScalarAsync("SELECT Price FROM dbo.Items WHERE Code = 'B'"));
        Assert.Equal(1500.50m, await _db.ScalarAsync("SELECT Price FROM dbo.Items WHERE Code = 'C'"));

        var second = await new SyncEngine().RunAsync(Settings(SyncMode.ExcelToSql));
        Assert.Equal(0, second.SqlInserted + second.SqlUpdated);
        Assert.Equal(4, await _db.ScalarAsync("SELECT COUNT(*) FROM dbo.Items"));
    }

    [SkippableFact]
    public async Task Invalid_rows_are_skipped_and_reported()
    {
        Skip.IfNot(_db.Available, $"Не задана переменная {SqlServerFixture.EnvVar}");
        await ResetTableAsync();
        WriteExcel(
            new object?[] { "C", "Вишня", "дорого", 1 },  // не число
            new object?[] { "D", "Дыня", -1, 1 },         // нарушает CHECK в SQL
            new object?[] { "E", "Ежевика", 3, 1 },
            new object?[] { "e", "Дубль", 4, 1 },         // дубликат ключа
            new object?[] { null, "Без ключа", 1, 1 });

        var result = await new SyncEngine().RunAsync(Settings(SyncMode.ExcelToSql));

        Assert.True(result.Success);
        Assert.Equal(1, result.SqlInserted);
        Assert.Equal(4, result.Errors.Count);
        Assert.Equal(1, await _db.ScalarAsync("SELECT COUNT(*) FROM dbo.Items WHERE Code IN ('C','D','E')"));
    }

    [SkippableFact]
    public async Task Abort_on_data_error_rolls_back_everything()
    {
        Skip.IfNot(_db.Available, $"Не задана переменная {SqlServerFixture.EnvVar}");
        await ResetTableAsync();
        WriteExcel(
            new object?[] { "A", "Яблоко", 99, 1 },
            new object?[] { "D", "Дыня", -1, 1 });
        var settings = Settings(SyncMode.ExcelToSql);
        settings.AbortOnDataError = true;

        var result = await new SyncEngine().RunAsync(settings);

        Assert.False(result.Success);
        Assert.Equal(10.00m, await _db.ScalarAsync("SELECT Price FROM dbo.Items WHERE Code = 'A'"));
        Assert.Equal(0, await _db.ScalarAsync("SELECT COUNT(*) FROM dbo.Items WHERE Code = 'D'"));
    }

    [SkippableFact]
    public async Task Dry_run_changes_nothing()
    {
        Skip.IfNot(_db.Available, $"Не задана переменная {SqlServerFixture.EnvVar}");
        await ResetTableAsync();
        WriteExcel(new object?[] { "A", "Яблоко", 99, 1 }, new object?[] { "N", "Новый", 1, 1 });
        var before = File.ReadAllBytes(ExcelPath);

        var result = await new SyncEngine().RunAsync(Settings(SyncMode.TwoWay), new SyncOptions { DryRun = true });

        Assert.True(result.Success);
        Assert.Equal(1, result.SqlUpdated);
        Assert.Equal(1, result.SqlInserted);
        Assert.Equal(2, result.ExcelInserted);
        Assert.Equal(10.00m, await _db.ScalarAsync("SELECT Price FROM dbo.Items WHERE Code = 'A'"));
        Assert.Equal(before, File.ReadAllBytes(ExcelPath));
    }

    [SkippableFact]
    public async Task Sql_to_excel_creates_file_and_updates_cells()
    {
        Skip.IfNot(_db.Available, $"Не задана переменная {SqlServerFixture.EnvVar}");
        await ResetTableAsync();

        var first = await new SyncEngine().RunAsync(Settings(SyncMode.SqlToExcel));
        Assert.True(first.Success, first.FatalError);
        Assert.Equal(3, first.ExcelInserted);
        Assert.True(File.Exists(ExcelPath));

        await _db.ExecAsync("UPDATE dbo.Items SET Name = N'Зелёное яблоко' WHERE Code = 'A'");
        var second = await new SyncEngine().RunAsync(Settings(SyncMode.SqlToExcel));
        Assert.Equal(1, second.ExcelUpdated);
        Assert.Equal(0, second.ExcelInserted);
        Assert.Contains(ReadExcel(), r => (string?)r[1] == "Зелёное яблоко");
    }

    [SkippableTheory]
    [InlineData(ConflictWinner.Excel, "Из Excel")]
    [InlineData(ConflictWinner.Sql, "Яблоко")]
    public async Task Two_way_sync_merges_both_sides_and_resolves_conflicts(ConflictWinner winner, string expectedName)
    {
        Skip.IfNot(_db.Available, $"Не задана переменная {SqlServerFixture.EnvVar}");
        await ResetTableAsync();
        WriteExcel(
            new object?[] { "A", "Из Excel", 10, 1 },   // конфликт
            new object?[] { "X", "Только в Excel", 7, 7 });
        var settings = Settings(SyncMode.TwoWay);
        settings.ConflictWinner = winner;

        var result = await new SyncEngine().RunAsync(settings);

        Assert.True(result.Success, result.FatalError);
        Assert.Equal(1, result.SqlInserted);                 // X → SQL
        Assert.Equal(2, result.ExcelInserted);               // B и S → Excel
        Assert.Equal(expectedName, await _db.ScalarAsync("SELECT Name FROM dbo.Items WHERE Code = 'A'"));
        var excel = ReadExcel();
        Assert.Equal(4, excel.Count);
        Assert.Equal(expectedName, excel.Single(r => (string?)r[0] == "A")[1]);

        var again = await new SyncEngine().RunAsync(settings);
        Assert.Equal(0, again.SqlInserted + again.SqlUpdated + again.ExcelInserted + again.ExcelUpdated);
    }

    [SkippableFact]
    public async Task Missing_table_and_column_are_fatal_errors()
    {
        Skip.IfNot(_db.Available, $"Не задана переменная {SqlServerFixture.EnvVar}");
        await ResetTableAsync();
        WriteExcel(new object?[] { "A", "Яблоко", 10, 1 });

        var s1 = Settings(SyncMode.ExcelToSql);
        s1.TableName = "dbo.NoSuchTable";
        var r1 = await new SyncEngine().RunAsync(s1);
        Assert.False(r1.Success);
        Assert.Contains("не найдена", r1.FatalError);

        var s2 = Settings(SyncMode.ExcelToSql);
        s2.Mappings[1].ExcelColumn = "Нет такой";
        var r2 = await new SyncEngine().RunAsync(s2);
        Assert.False(r2.Success);
        Assert.Contains("Нет такой", r2.FatalError);
    }

    [Fact]
    public async Task Bad_connection_string_is_reported_without_exception()
    {
        WriteExcel(new object?[] { "A", "Яблоко", 10, 1 });
        var s = Settings(SyncMode.ExcelToSql);
        s.ConnectionString = "Server=127.0.0.1,1;Database=x;User Id=u;Password=p;Connect Timeout=2;TrustServerCertificate=true";

        var result = await new SyncEngine().RunAsync(s);

        Assert.False(result.Success);
        Assert.Contains("подключиться", result.FatalError);
    }
}
