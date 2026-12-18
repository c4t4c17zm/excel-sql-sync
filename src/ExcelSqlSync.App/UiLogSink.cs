using Serilog.Core;
using Serilog.Events;

namespace ExcelSqlSync.App;

/// <summary>Приёмник Serilog, передающий записи журнала в окно.</summary>
internal sealed class UiLogSink : ILogEventSink
{
    public event Action<string, LogEventLevel>? Message;

    public void Emit(LogEvent logEvent)
    {
        var text = $"{logEvent.Timestamp:HH:mm:ss} {Level(logEvent.Level)} {logEvent.RenderMessage()}";
        if (logEvent.Exception is not null) text += Environment.NewLine + logEvent.Exception.Message;
        Message?.Invoke(text, logEvent.Level);
    }

    private static string Level(LogEventLevel level) => level switch
    {
        LogEventLevel.Warning => "[!]",
        LogEventLevel.Error or LogEventLevel.Fatal => "[X]",
        _ => "   "
    };
}
