using ExcelSqlSync.Cli;
using ExcelSqlSync.Core.Settings;

namespace ExcelSqlSync.Tests;

public class SettingsTests
{
    private static SyncSettings Valid() => new()
    {
        ExcelFilePath = "a.xlsx",
        ConnectionString = "Server=.;Database=x;Integrated Security=true",
        TableName = "dbo.T",
        Mappings =
        {
            new ColumnMapping { ExcelColumn = "Артикул", SqlColumn = "Sku", IsKey = true },
            new ColumnMapping { ExcelColumn = "Цена", SqlColumn = "Price" }
        }
    };

    [Fact]
    public void Valid_settings_have_no_errors() => Assert.Empty(Valid().Validate());

    [Fact]
    public void Missing_key_is_reported()
    {
        var s = Valid();
        s.Mappings[0].IsKey = false;
        Assert.Contains(s.Validate(), e => e.Contains("ключевая", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void Duplicate_mapping_is_reported()
    {
        var s = Valid();
        s.Mappings.Add(new ColumnMapping { ExcelColumn = "цена", SqlColumn = "Other" });
        Assert.Contains(s.Validate(), e => e.Contains("несколько раз"));
    }

    [Fact]
    public void Settings_round_trip_through_json_with_cyrillic()
    {
        var path = Path.Combine(Path.GetTempPath(), $"settings-{Guid.NewGuid():N}.json");
        try
        {
            var s = Valid();
            s.Mode = SyncMode.TwoWay;
            s.Schedule.Enabled = true;
            SettingsStore.Save(s, path);

            var text = File.ReadAllText(path);
            Assert.Contains("Артикул", text);
            Assert.Contains("\"TwoWay\"", text);

            var loaded = SettingsStore.Load(path);
            Assert.Equal(SyncMode.TwoWay, loaded.Mode);
            Assert.True(loaded.Schedule.Enabled);
            Assert.Equal("Sku", loaded.KeyMapping!.SqlColumn);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Relative_excel_path_is_resolved_from_settings_folder()
    {
        var settings = Path.Combine(Path.GetTempPath(), "cfg", "settings.json");
        Assert.Equal(Path.Combine(Path.GetTempPath(), "cfg", "data.xlsx"), SettingsStore.ResolvePath("data.xlsx", settings));
    }

    [Fact]
    public void Command_line_overrides_settings()
    {
        var o = CommandLineOptions.Parse(new[] { "--mode", "sql-to-excel", "-t", "dbo.Other", "--dry-run" });
        var s = Valid();
        o.ApplyTo(s);
        Assert.Equal(SyncMode.SqlToExcel, s.Mode);
        Assert.Equal("dbo.Other", s.TableName);
        Assert.True(o.DryRun);
    }

    [Fact]
    public void Unknown_argument_is_rejected()
    {
        Assert.Throws<ArgumentException>(() => CommandLineOptions.Parse(new[] { "--bogus" }));
    }
}
