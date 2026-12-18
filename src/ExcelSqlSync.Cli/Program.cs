using System.Text;
using ExcelSqlSync.Cli;
using ExcelSqlSync.Core;
using ExcelSqlSync.Core.Logging;
using ExcelSqlSync.Core.Settings;
using ExcelSqlSync.Core.Sync;
using Serilog;

try
{
    Console.OutputEncoding = Encoding.UTF8;
}
catch (IOException)
{
    // Нет консоли (например, вывод перенаправлен в файл из Планировщика) — оставляем кодировку по умолчанию.
}

CommandLineOptions options;
try
{
    options = CommandLineOptions.Parse(args);
}
catch (Exception ex) when (ex is ArgumentException)
{
    Console.Error.WriteLine(ex.Message);
    Console.Error.WriteLine("Справка: ExcelSqlSync.Cli.exe --help");
    return 3;
}

if (options.ShowHelp)
{
    Console.WriteLine(CommandLineOptions.HelpText);
    return 0;
}

SyncSettings settings;
try
{
    settings = SettingsStore.Load(options.SettingsPath);
}
catch (SyncException ex)
{
    Console.Error.WriteLine(ex.Message);
    return 2;
}
options.ApplyTo(settings);

Log.Logger = LogSetup.CreateConfiguration(settings.LogDirectory, options.Verbose)
    .WriteTo.Console(outputTemplate: "{Timestamp:HH:mm:ss} [{Level:u3}] {Message:lj}{NewLine}{Exception}")
    .CreateLogger();

using var cts = new CancellationTokenSource();
Console.CancelKeyPress += (_, e) =>
{
    e.Cancel = true;
    cts.Cancel();
};

try
{
    var engine = new SyncEngine(Log.Logger);
    var result = await engine.RunAsync(settings, new SyncOptions
    {
        DryRun = options.DryRun,
        SettingsFilePath = options.SettingsPath
    }, cts.Token);

    return !result.Success ? 2 : result.Errors.Count > 0 ? 1 : 0;
}
finally
{
    await Log.CloseAndFlushAsync();
}
