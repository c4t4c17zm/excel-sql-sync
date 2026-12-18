namespace ExcelSqlSync.Core;

/// <summary>Ошибка, после которой синхронизация не может продолжаться (подключение, файл, настройки).</summary>
public class SyncException : Exception
{
    public SyncException(string message) : base(message) { }
    public SyncException(string message, Exception inner) : base(message, inner) { }
}
