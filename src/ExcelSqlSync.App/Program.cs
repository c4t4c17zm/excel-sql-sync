using ExcelSqlSync.Core.Settings;

namespace ExcelSqlSync.App;

internal static class Program
{
    /// <summary>
    /// Точка входа окна. Необязательный аргумент — путь к файлу настроек:
    /// ExcelSqlSync.exe "D:\sync\settings.json"
    /// Для запуска без окна (Планировщик заданий) используйте ExcelSqlSync.Cli.exe.
    /// </summary>
    [STAThread]
    private static void Main(string[] args)
    {
        ApplicationConfiguration.Initialize();
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) =>
            MessageBox.Show(e.Exception.Message, "Непредвиденная ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);

        var settingsPath = args.Length > 0 ? Path.GetFullPath(args[0]) : SettingsStore.DefaultPath;
        Application.Run(new MainForm(settingsPath));
    }
}
