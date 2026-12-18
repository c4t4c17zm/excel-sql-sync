using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Unicode;

namespace ExcelSqlSync.Core.Settings;

/// <summary>Чтение и запись settings.json.</summary>
public static class SettingsStore
{
    public const string DefaultFileName = "settings.json";

    private static readonly JsonSerializerOptions Options = new()
    {
        WriteIndented = true,
        PropertyNameCaseInsensitive = true,
        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true,
        Encoder = JavaScriptEncoder.Create(UnicodeRanges.All),
        Converters = { new JsonStringEnumConverter() }
    };

    public static string DefaultPath => Path.Combine(AppContext.BaseDirectory, DefaultFileName);

    public static SyncSettings Load(string path)
    {
        if (!File.Exists(path))
            throw new SyncException($"Файл настроек не найден: {path}");

        try
        {
            var json = File.ReadAllText(path);
            return JsonSerializer.Deserialize<SyncSettings>(json, Options)
                   ?? throw new SyncException($"Файл настроек пуст: {path}");
        }
        catch (JsonException ex)
        {
            throw new SyncException($"Ошибка в файле настроек {path}: {ex.Message}", ex);
        }
    }

    /// <summary>Загружает настройки, а если файла нет — возвращает настройки по умолчанию.</summary>
    public static SyncSettings LoadOrDefault(string path) =>
        File.Exists(path) ? Load(path) : new SyncSettings();

    public static void Save(SyncSettings settings, string path)
    {
        var dir = Path.GetDirectoryName(Path.GetFullPath(path));
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        // Пишем во временный файл и подменяем, чтобы не испортить настройки при сбое.
        var tmp = path + ".tmp";
        File.WriteAllText(tmp, JsonSerializer.Serialize(settings, Options));
        File.Move(tmp, path, overwrite: true);
    }

    /// <summary>Превращает относительный путь из настроек в абсолютный относительно папки settings.json.</summary>
    public static string ResolvePath(string path, string? settingsFilePath)
    {
        if (string.IsNullOrWhiteSpace(path) || Path.IsPathRooted(path)) return path;
        var baseDir = settingsFilePath is null
            ? AppContext.BaseDirectory
            : Path.GetDirectoryName(Path.GetFullPath(settingsFilePath)) ?? AppContext.BaseDirectory;
        return Path.GetFullPath(Path.Combine(baseDir, path));
    }
}
