using System.Text;
using ExcelSqlSync.Core.Settings;

namespace ExcelSqlSync.Core.Sync;

/// <summary>Ошибка в конкретной строке данных.</summary>
public sealed record RowError(string Source, int? RowNumber, string? Key, string Message)
{
    public override string ToString()
    {
        var where = RowNumber is null ? Source : $"{Source}, строка {RowNumber}";
        return Key is null ? $"[{where}] {Message}" : $"[{where}, ключ {Key}] {Message}";
    }
}

/// <summary>Итог синхронизации.</summary>
public sealed class SyncResult
{
    public SyncMode Mode { get; init; }
    public bool DryRun { get; init; }
    public bool Success { get; set; }
    public string? FatalError { get; set; }

    public int SqlInserted { get; set; }
    public int SqlUpdated { get; set; }
    public int ExcelInserted { get; set; }
    public int ExcelUpdated { get; set; }
    public int Unchanged { get; set; }
    public List<RowError> Errors { get; } = new();
    public TimeSpan Duration { get; set; }

    public bool HasErrors => FatalError is not null || Errors.Count > 0;

    public string Summary
    {
        get
        {
            var sb = new StringBuilder();
            sb.Append(DryRun ? "Пробный запуск (изменения не сохранены): " : "");
            if (!Success)
            {
                sb.Append("синхронизация не выполнена");
                if (FatalError is not null) sb.Append(": ").Append(FatalError);
                return sb.ToString();
            }
            if (Mode != SyncMode.SqlToExcel) sb.Append($"SQL: добавлено {SqlInserted}, обновлено {SqlUpdated}; ");
            if (Mode != SyncMode.ExcelToSql) sb.Append($"Excel: добавлено {ExcelInserted}, обновлено {ExcelUpdated}; ");
            sb.Append($"без изменений {Unchanged}; ошибок {Errors.Count}; время {Duration.TotalSeconds:0.0} с");
            return sb.ToString();
        }
    }
}
