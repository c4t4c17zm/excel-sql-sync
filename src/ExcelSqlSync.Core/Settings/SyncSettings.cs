namespace ExcelSqlSync.Core.Settings;

/// <summary>Все настройки синхронизации. Сериализуются в settings.json.</summary>
public sealed class SyncSettings
{
    /// <summary>Путь к файлу .xlsx. Относительный путь считается от папки settings.json.</summary>
    public string ExcelFilePath { get; set; } = "";

    /// <summary>Имя листа. Пусто — первый лист книги.</summary>
    public string WorksheetName { get; set; } = "";

    /// <summary>Номер строки с заголовками (начиная с 1).</summary>
    public int HeaderRow { get; set; } = 1;

    public string ConnectionString { get; set; } = "";

    /// <summary>Таблица SQL, например dbo.Products.</summary>
    public string TableName { get; set; } = "";

    public List<ColumnMapping> Mappings { get; set; } = new();

    public SyncMode Mode { get; set; } = SyncMode.ExcelToSql;

    public ConflictWinner ConflictWinner { get; set; } = ConflictWinner.Excel;

    /// <summary>
    /// true — любая ошибка в данных откатывает всю синхронизацию;
    /// false — строки с ошибками пропускаются и попадают в журнал, остальные применяются.
    /// </summary>
    public bool AbortOnDataError { get; set; }

    public int CommandTimeoutSeconds { get; set; } = 60;

    /// <summary>Папка журналов. Относительный путь считается от папки программы.</summary>
    public string LogDirectory { get; set; } = "logs";

    public ScheduleSettings Schedule { get; set; } = new();

    public ColumnMapping? KeyMapping => Mappings.FirstOrDefault(m => m.IsKey);

    public SyncSettings Clone()
    {
        var copy = (SyncSettings)MemberwiseClone();
        copy.Mappings = Mappings.Select(m => new ColumnMapping
        {
            ExcelColumn = m.ExcelColumn,
            SqlColumn = m.SqlColumn,
            IsKey = m.IsKey
        }).ToList();
        copy.Schedule = new ScheduleSettings { Enabled = Schedule.Enabled, IntervalMinutes = Schedule.IntervalMinutes };
        return copy;
    }

    /// <summary>Проверяет настройки и возвращает список проблем (пустой — всё в порядке).</summary>
    public IReadOnlyList<string> Validate()
    {
        var errors = new List<string>();
        if (string.IsNullOrWhiteSpace(ExcelFilePath)) errors.Add("Не указан файл Excel.");
        if (string.IsNullOrWhiteSpace(ConnectionString)) errors.Add("Не указана строка подключения.");
        if (string.IsNullOrWhiteSpace(TableName)) errors.Add("Не указана таблица SQL.");
        if (HeaderRow < 1) errors.Add("Номер строки заголовков должен быть не меньше 1.");
        if (CommandTimeoutSeconds < 1) errors.Add("Таймаут команды должен быть положительным.");
        if (Schedule.IntervalMinutes < 1) errors.Add("Интервал расписания должен быть не меньше 1 минуты.");

        if (Mappings.Count == 0)
        {
            errors.Add("Нет сопоставлений колонок.");
            return errors;
        }

        foreach (var (m, i) in Mappings.Select((m, i) => (m, i + 1)))
        {
            if (string.IsNullOrWhiteSpace(m.ExcelColumn) || string.IsNullOrWhiteSpace(m.SqlColumn))
                errors.Add($"Сопоставление №{i}: должны быть заполнены обе колонки.");
        }

        var keys = Mappings.Count(m => m.IsKey);
        if (keys == 0) errors.Add("Не выбрана ключевая колонка.");
        if (keys > 1) errors.Add("Ключевая колонка должна быть одна.");

        foreach (var dup in Mappings.GroupBy(m => m.ExcelColumn.Trim(), StringComparer.OrdinalIgnoreCase).Where(g => g.Count() > 1))
            errors.Add($"Колонка Excel «{dup.Key}» сопоставлена несколько раз.");
        foreach (var dup in Mappings.GroupBy(m => m.SqlColumn.Trim(), StringComparer.OrdinalIgnoreCase).Where(g => g.Count() > 1))
            errors.Add($"Колонка SQL «{dup.Key}» сопоставлена несколько раз.");

        return errors;
    }
}

public sealed class ScheduleSettings
{
    /// <summary>Запускать синхронизацию по таймеру, пока открыто окно программы.</summary>
    public bool Enabled { get; set; }

    public int IntervalMinutes { get; set; } = 60;
}
