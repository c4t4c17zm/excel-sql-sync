namespace ExcelSqlSync.Core.Settings;

/// <summary>Сопоставление колонки Excel (по заголовку) с колонкой таблицы SQL.</summary>
public sealed class ColumnMapping
{
    /// <summary>Текст заголовка колонки в Excel.</summary>
    public string ExcelColumn { get; set; } = "";

    /// <summary>Имя колонки в таблице SQL.</summary>
    public string SqlColumn { get; set; } = "";

    /// <summary>Ключевая колонка: по ней строки сопоставляются между Excel и SQL.</summary>
    public bool IsKey { get; set; }

    public override string ToString() => $"{ExcelColumn} -> {SqlColumn}{(IsKey ? " (ключ)" : "")}";
}
