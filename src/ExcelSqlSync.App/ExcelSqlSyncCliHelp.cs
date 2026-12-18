namespace ExcelSqlSync.App;

internal static class ExcelSqlSyncCliHelp
{
    public const string Text = """
        Для запуска без окна (например, из Планировщика заданий Windows) используйте ExcelSqlSync.Cli.exe:

        ExcelSqlSync.Cli.exe --settings settings.json [параметры]

          -m, --mode ExcelToSql | SqlToExcel | TwoWay
          -f, --excel <файл.xlsx>     -w, --sheet <лист>
          -c, --connection <строка>   -t, --table <таблица>
          --winner Excel | Sql        --dry-run
          --abort-on-error            --log-dir <папка>
          -v, --verbose               -h, --help

        Коды возврата: 0 — успешно, 1 — были ошибки в строках,
        2 — синхронизация не выполнена, 3 — неверные параметры.
        """;
}
