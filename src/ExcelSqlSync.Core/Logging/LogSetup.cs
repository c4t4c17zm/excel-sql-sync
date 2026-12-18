using Serilog;
using Serilog.Events;

namespace ExcelSqlSync.Core.Logging;

public static class LogSetup
{
    public const string OutputTemplate = "{Timestamp:yyyy-MM-dd HH:mm:ss} [{Level:u3}] {Message:lj}{NewLine}{Exception}";

    /// <summary>
    /// Базовая конфигурация журнала: файл logs/sync-ГГГГММДД.log с ротацией по дням (хранятся 30 файлов).
    /// </summary>
    public static LoggerConfiguration CreateConfiguration(string logDirectory, bool verbose = false)
    {
        var dir = Path.IsPathRooted(logDirectory)
            ? logDirectory
            : Path.Combine(AppContext.BaseDirectory, string.IsNullOrWhiteSpace(logDirectory) ? "logs" : logDirectory);

        return new LoggerConfiguration()
            .MinimumLevel.Is(verbose ? LogEventLevel.Debug : LogEventLevel.Information)
            .WriteTo.File(
                Path.Combine(dir, "sync-.log"),
                rollingInterval: RollingInterval.Day,
                retainedFileCountLimit: 30,
                outputTemplate: OutputTemplate,
                encoding: System.Text.Encoding.UTF8,
                shared: true);
    }
}
