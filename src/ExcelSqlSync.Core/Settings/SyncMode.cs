namespace ExcelSqlSync.Core.Settings;

/// <summary>Направление синхронизации.</summary>
public enum SyncMode
{
    /// <summary>Данные из Excel добавляются/обновляются в таблице SQL.</summary>
    ExcelToSql,

    /// <summary>Данные из таблицы SQL добавляются/обновляются в листе Excel.</summary>
    SqlToExcel,

    /// <summary>Двусторонняя синхронизация по ключевой колонке.</summary>
    TwoWay
}

/// <summary>Чья версия побеждает в двустороннем режиме, если строка изменена с обеих сторон.</summary>
public enum ConflictWinner
{
    Excel,
    Sql
}
