using ExcelSqlSync.Core.Settings;

namespace ExcelSqlSync.Cli;

/// <summary>Разбор параметров командной строки (без сторонних библиотек).</summary>
public sealed class CommandLineOptions
{
    public string SettingsPath { get; private set; } = SettingsStore.DefaultPath;
    public SyncMode? Mode { get; private set; }
    public string? ExcelFile { get; private set; }
    public string? Sheet { get; private set; }
    public string? Connection { get; private set; }
    public string? Table { get; private set; }
    public ConflictWinner? Winner { get; private set; }
    public string? LogDirectory { get; private set; }
    public bool DryRun { get; private set; }
    public bool AbortOnError { get; private set; }
    public bool Verbose { get; private set; }
    public bool ShowHelp { get; private set; }

    public static CommandLineOptions Parse(IReadOnlyList<string> args)
    {
        var o = new CommandLineOptions();
        for (var i = 0; i < args.Count; i++)
        {
            var arg = args[i];
            string Next() => i + 1 < args.Count && !args[i + 1].StartsWith("--")
                ? args[++i]
                : throw new ArgumentException($"Для параметра {arg} не указано значение.");

            switch (arg.ToLowerInvariant())
            {
                case "-s" or "--settings": o.SettingsPath = Path.GetFullPath(Next()); break;
                case "-m" or "--mode": o.Mode = ParseMode(Next()); break;
                case "-f" or "--excel": o.ExcelFile = Path.GetFullPath(Next()); break;
                case "-w" or "--sheet": o.Sheet = Next(); break;
                case "-c" or "--connection": o.Connection = Next(); break;
                case "-t" or "--table": o.Table = Next(); break;
                case "--winner": o.Winner = Enum.Parse<ConflictWinner>(Next(), ignoreCase: true); break;
                case "--log-dir": o.LogDirectory = Next(); break;
                case "--dry-run": o.DryRun = true; break;
                case "--abort-on-error": o.AbortOnError = true; break;
                case "-v" or "--verbose": o.Verbose = true; break;
                case "-h" or "--help" or "/?": o.ShowHelp = true; break;
                default: throw new ArgumentException($"Неизвестный параметр: {arg}");
            }
        }
        return o;
    }

    /// <summary>Накладывает параметры командной строки поверх настроек из файла.</summary>
    public void ApplyTo(SyncSettings s)
    {
        if (Mode is { } mode) s.Mode = mode;
        if (ExcelFile is not null) s.ExcelFilePath = ExcelFile;
        if (Sheet is not null) s.WorksheetName = Sheet;
        if (Connection is not null) s.ConnectionString = Connection;
        if (Table is not null) s.TableName = Table;
        if (Winner is { } w) s.ConflictWinner = w;
        if (LogDirectory is not null) s.LogDirectory = LogDirectory;
        if (AbortOnError) s.AbortOnDataError = true;
    }

    private static SyncMode ParseMode(string value) => value.ToLowerInvariant().Replace("-", "").Replace("_", "") switch
    {
        "exceltosql" or "e2s" or "excel2sql" => SyncMode.ExcelToSql,
        "sqltoexcel" or "s2e" or "sql2excel" => SyncMode.SqlToExcel,
        "twoway" or "both" or "bidirectional" => SyncMode.TwoWay,
        _ => throw new ArgumentException($"Неизвестный режим «{value}». Допустимо: ExcelToSql, SqlToExcel, TwoWay.")
    };

    public const string HelpText = """
        Excel SQL Sync — консольный режим (для Планировщика заданий Windows).

        Использование:
          ExcelSqlSync.Cli.exe [параметры]

        Параметры (все необязательны, переопределяют значения из settings.json):
          -s, --settings <путь>     файл настроек (по умолчанию settings.json рядом с программой)
          -m, --mode <режим>        ExcelToSql | SqlToExcel | TwoWay
          -f, --excel <путь>        файл .xlsx
          -w, --sheet <имя>         лист Excel
          -c, --connection <строка> строка подключения к SQL Server
          -t, --table <имя>         таблица, например dbo.Products
              --winner <сторона>    Excel | Sql — кто побеждает при конфликте в режиме TwoWay
              --log-dir <путь>      папка журналов
              --dry-run             пробный запуск: показать изменения, но ничего не сохранять
              --abort-on-error      откатить всё при первой ошибке в данных
          -v, --verbose             подробный журнал (каждая строка)
          -h, --help                эта справка

        Коды возврата:
          0 — успешно, 1 — выполнено, но были ошибки в строках,
          2 — синхронизация не выполнена (подключение, файл, настройки), 3 — неверные параметры.

        Пример для Планировщика заданий:
          schtasks /Create /TN "ExcelSqlSync" /SC HOURLY /TR "\"C:\Tools\ExcelSqlSync\ExcelSqlSync.Cli.exe\" --settings \"C:\Tools\ExcelSqlSync\settings.json\""
        """;
}
