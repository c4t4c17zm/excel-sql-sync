using System.Data;
using System.Diagnostics;
using System.Globalization;
using ClosedXML.Excel;
using ExcelSqlSync.Core.Excel;
using ExcelSqlSync.Core.Settings;
using ExcelSqlSync.Core.Sql;
using Microsoft.Data.SqlClient;
using Serilog;

namespace ExcelSqlSync.Core.Sync;

public sealed class SyncOptions
{
    /// <summary>Выполнить всё, но откатить транзакцию и не сохранять Excel.</summary>
    public bool DryRun { get; init; }

    /// <summary>Путь к settings.json — относительно него разрешается путь к файлу Excel.</summary>
    public string? SettingsFilePath { get; init; }
}

/// <summary>
/// Синхронизация листа Excel и таблицы SQL Server по ключевой колонке.
/// Все изменения в SQL выполняются в одной транзакции; файл Excel подменяется только после коммита.
/// </summary>
public sealed class SyncEngine
{
    private const string SqlSource = "SQL";
    private const string ExcelSource = "Excel";
    private readonly ILogger _log;

    public SyncEngine(ILogger? logger = null)
    {
        _log = logger ?? Log.Logger;
    }

    public async Task<SyncResult> RunAsync(SyncSettings settings, SyncOptions? options = null, CancellationToken ct = default)
    {
        options ??= new SyncOptions();
        var result = new SyncResult { Mode = settings.Mode, DryRun = options.DryRun };
        var sw = Stopwatch.StartNew();

        try
        {
            await RunCoreAsync(settings, options, result, ct).ConfigureAwait(false);
            result.Success = true;
        }
        catch (DataErrorsException)
        {
            result.FatalError = $"найдено ошибок в данных: {result.Errors.Count}; включён режим «прерывать при ошибке данных», изменения отменены";
        }
        catch (SyncException ex)
        {
            result.FatalError = ex.Message;
        }
        catch (SqlException ex)
        {
            result.FatalError = $"ошибка SQL Server ({ex.Number}): {ex.Message}";
        }
        catch (OperationCanceledException)
        {
            result.FatalError = "операция отменена";
        }
        catch (Exception ex)
        {
            _log.Error(ex, "Непредвиденная ошибка синхронизации");
            result.FatalError = $"непредвиденная ошибка: {ex.Message}";
        }

        sw.Stop();
        result.Duration = sw.Elapsed;

        if (result.Success && result.Errors.Count == 0) _log.Information("Готово. {Summary:l}", result.Summary);
        else if (result.Success) _log.Warning("Готово с ошибками. {Summary:l}", result.Summary);
        else _log.Error("Ошибка. {Summary:l}", result.Summary);

        return result;
    }

    private async Task RunCoreAsync(SyncSettings settings, SyncOptions options, SyncResult result, CancellationToken ct)
    {
        var problems = settings.Validate();
        if (problems.Count > 0) throw new SyncException("Неверные настройки: " + string.Join(" ", problems));

        var excelPath = SettingsStore.ResolvePath(settings.ExcelFilePath, options.SettingsFilePath);
        var mode = settings.Mode;
        var writesSql = mode != SyncMode.SqlToExcel;
        var writesExcel = mode != SyncMode.ExcelToSql;

        _log.Information("Старт синхронизации: режим {Mode}{DryRun:l}, файл {File:l}, таблица {Table:l}",
            mode, options.DryRun ? " (пробный запуск)" : "", excelPath, settings.TableName);

        await using var connection = await SqlTableGateway.OpenConnectionAsync(settings.ConnectionString, ct).ConfigureAwait(false);
        _log.Information("Подключено к {Server:l}, база {Database:l}", connection.DataSource, connection.Database);

        await using var tx = (SqlTransaction)await connection.BeginTransactionAsync(IsolationLevel.ReadCommitted, ct).ConfigureAwait(false);
        var table = await SqlTableGateway.OpenTableAsync(connection, tx, settings.TableName, settings.CommandTimeoutSeconds, ct).ConfigureAwait(false);

        // --- Колонки SQL ---
        var mappings = settings.Mappings;
        var sqlColumns = new List<SqlColumnInfo>();
        foreach (var m in mappings)
        {
            if (!table.Columns.TryGetValue(m.SqlColumn.Trim(), out var col))
                throw new SyncException($"Колонка «{m.SqlColumn}» не найдена в таблице {table.QuotedName}.");
            if (col.Kind == ValueKind.Unsupported)
                throw new SyncException($"Тип колонки {col} не поддерживается.");
            if (writesSql && (col.IsComputed || col.IsIdentity))
                throw new SyncException($"Колонка {col.Name} вычисляемая или IDENTITY — в неё нельзя записывать. Уберите её из сопоставления или выберите режим «SQL → Excel».");
            sqlColumns.Add(col);
        }
        var keyIndex = mappings.FindIndex(m => m.IsKey);
        var keyColumn = sqlColumns[keyIndex];
        var valueIndexes = Enumerable.Range(0, mappings.Count).Where(i => i != keyIndex).ToArray();

        // --- Лист Excel ---
        using var excel = ExcelSheet.Open(excelPath, settings.WorksheetName, settings.HeaderRow, createIfMissing: mode == SyncMode.SqlToExcel);
        var excelColumns = new List<int>();
        foreach (var m in mappings)
        {
            var col = mode == SyncMode.SqlToExcel || excel.IsNew
                ? excel.EnsureColumn(m.ExcelColumn)
                : excel.FindColumn(m.ExcelColumn)
                  ?? throw new SyncException($"Колонка «{m.ExcelColumn}» не найдена в строке заголовков №{settings.HeaderRow} листа «{excel.SheetName}».");
            excelColumns.Add(col);
        }

        // Ключи, которые нельзя трогать ни с одной стороны (ошибки или дубли).
        var blockedKeys = new HashSet<object>(ValueConverter.KeyComparer);

        var excelRows = ReadExcel(excel, excelColumns, sqlColumns, keyIndex, mode, result, blockedKeys);
        var sqlRows = await ReadSqlAsync(table, sqlColumns, keyIndex, tx, result, blockedKeys, ct).ConfigureAwait(false);
        _log.Information("Прочитано строк: Excel {ExcelCount}, SQL {SqlCount}", excelRows.Count, sqlRows.Count);

        if (settings.AbortOnDataError && result.Errors.Count > 0) throw new DataErrorsException();

        var sqlWriteColumns = valueIndexes.Select(i => sqlColumns[i]).ToList();
        var allSqlColumns = sqlColumns;

        // --- Сравнение и применение ---
        foreach (var (key, ex) in excelRows)
        {
            ct.ThrowIfCancellationRequested();
            if (blockedKeys.Contains(key)) continue;

            if (sqlRows.TryGetValue(key, out var sq))
            {
                var diff = valueIndexes.Where(i => !ValueConverter.AreEqual(ex.Values[i], sq[i], sqlColumns[i])).ToList();
                if (diff.Count == 0)
                {
                    result.Unchanged++;
                    continue;
                }

                var excelWins = mode == SyncMode.ExcelToSql || (mode == SyncMode.TwoWay && settings.ConflictWinner == ConflictWinner.Excel);
                if (excelWins)
                {
                    var values = valueIndexes.Select(i => ex.Values[i]).ToList();
                    await WriteSqlAsync(result, settings, tx, ex.RowNumber, key, async () =>
                    {
                        var n = await table.UpdateAsync(keyColumn, sq[keyIndex]!, sqlWriteColumns, values, tx, ct).ConfigureAwait(false);
                        if (n == 0) throw new SyncException("строка не найдена в SQL при обновлении");
                        result.SqlUpdated++;
                        _log.Debug("SQL: обновлена строка {Key} ({Columns})", Show(key), string.Join(", ", diff.Select(i => sqlColumns[i].Name)));
                    }).ConfigureAwait(false);
                }
                else
                {
                    foreach (var i in diff) excel.SetValue(ex.RowNumber, excelColumns[i], sq[i], sqlColumns[i]);
                    result.ExcelUpdated++;
                    _log.Debug("Excel: обновлена строка {Row} (ключ {Key})", ex.RowNumber, Show(key));
                }
            }
            else if (writesSql)
            {
                await WriteSqlAsync(result, settings, tx, ex.RowNumber, key, async () =>
                {
                    await table.InsertAsync(allSqlColumns, ex.Values, tx, ct).ConfigureAwait(false);
                    result.SqlInserted++;
                    _log.Debug("SQL: добавлена строка {Key}", Show(key));
                }).ConfigureAwait(false);
            }
        }

        if (writesExcel)
        {
            foreach (var (key, sq) in sqlRows)
            {
                ct.ThrowIfCancellationRequested();
                if (blockedKeys.Contains(key) || excelRows.ContainsKey(key)) continue;
                var row = excel.AppendRow();
                for (var i = 0; i < sqlColumns.Count; i++) excel.SetValue(row, excelColumns[i], sq[i], sqlColumns[i]);
                result.ExcelInserted++;
                _log.Debug("Excel: добавлена строка {Row} (ключ {Key})", row, Show(key));
            }
        }

        // --- Фиксация ---
        if (options.DryRun)
        {
            await tx.RollbackAsync(ct).ConfigureAwait(false);
            _log.Information("Пробный запуск: транзакция откатена, файл Excel не изменён");
            return;
        }

        if (writesExcel && excel.IsModified)
        {
            excel.EnsureWritable();
            var tmp = excel.SaveToTemp();
            try
            {
                await tx.CommitAsync(CancellationToken.None).ConfigureAwait(false);
            }
            catch
            {
                ExcelSheet.TryDelete(tmp);
                throw;
            }

            try
            {
                excel.ReplaceOriginal(tmp);
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException)
            {
                throw new SyncException($"Изменения в SQL сохранены, но файл Excel заменить не удалось ({e.Message}). Новая версия файла: {tmp}", e);
            }
        }
        else
        {
            await tx.CommitAsync(CancellationToken.None).ConfigureAwait(false);
        }
    }

    private Dictionary<object, ExcelRecord> ReadExcel(
        ExcelSheet excel, List<int> excelColumns, List<SqlColumnInfo> sqlColumns, int keyIndex,
        SyncMode mode, SyncResult result, HashSet<object> blockedKeys)
    {
        var rows = new Dictionary<object, ExcelRecord>(ValueConverter.KeyComparer);
        foreach (var (rowNumber, cells) in excel.ReadRows(excelColumns))
        {
            if (!ValueConverter.TryFromExcel(cells[keyIndex], sqlColumns[keyIndex], out var key, out var keyError) || key is null)
            {
                AddError(result, ExcelSource, rowNumber, null, $"ключ «{sqlColumns[keyIndex].Name}»: {keyError ?? "пустое значение"}");
                continue;
            }

            var values = new object?[cells.Length];
            values[keyIndex] = key;
            var rowErrors = new List<string>();
            for (var i = 0; i < cells.Length; i++)
            {
                if (i == keyIndex) continue;
                if (ValueConverter.TryFromExcel(cells[i], sqlColumns[i], out var v, out var err))
                    values[i] = v;
                else if (mode == SyncMode.SqlToExcel)
                    values[i] = InvalidCell.Instance; // будет перезаписано значением из SQL
                else
                    rowErrors.Add($"колонка «{sqlColumns[i].Name}»: {err}");
            }

            if (rows.TryGetValue(key, out var first))
            {
                AddError(result, ExcelSource, rowNumber, Show(key), $"дубликат ключа (первое вхождение в строке {first.RowNumber}), строка пропущена");
                continue;
            }

            rows[key] = new ExcelRecord(rowNumber, values);
            if (rowErrors.Count > 0)
            {
                blockedKeys.Add(key);
                AddError(result, ExcelSource, rowNumber, Show(key), string.Join("; ", rowErrors) + " — строка пропущена");
            }
        }
        return rows;
    }

    private async Task<Dictionary<object, object?[]>> ReadSqlAsync(
        SqlTableGateway table, List<SqlColumnInfo> sqlColumns, int keyIndex, SqlTransaction tx,
        SyncResult result, HashSet<object> blockedKeys, CancellationToken ct)
    {
        var rows = new Dictionary<object, object?[]>(ValueConverter.KeyComparer);
        foreach (var row in await table.ReadRowsAsync(sqlColumns, tx, ct).ConfigureAwait(false))
        {
            var key = row[keyIndex];
            if (key is null)
            {
                AddError(result, SqlSource, null, null, $"строка с пустым ключом «{sqlColumns[keyIndex].Name}» пропущена");
                continue;
            }
            if (!rows.TryAdd(key, row) && blockedKeys.Add(key))
                AddError(result, SqlSource, null, Show(key), "ключ встречается в таблице несколько раз — строки с этим ключом не синхронизируются");
        }
        return rows;
    }

    /// <summary>Выполняет запись одной строки под точкой сохранения: при ошибке откатывается только эта строка.</summary>
    private async Task WriteSqlAsync(SyncResult result, SyncSettings settings, SqlTransaction tx, int rowNumber, object key, Func<Task> action)
    {
        const string savepoint = "row";
        tx.Save(savepoint);
        try
        {
            await action().ConfigureAwait(false);
        }
        catch (Exception ex) when (ex is SqlException or SyncException or OverflowException)
        {
            tx.Rollback(savepoint);
            var message = ex is SqlException sqlEx ? $"ошибка SQL Server ({sqlEx.Number}): {sqlEx.Message}" : ex.Message;
            AddError(result, ExcelSource, rowNumber, Show(key), message);
            if (settings.AbortOnDataError) throw new DataErrorsException();
        }
    }

    private void AddError(SyncResult result, string source, int? row, string? key, string message)
    {
        var error = new RowError(source, row, key, message);
        result.Errors.Add(error);
        _log.Warning("{Error:l}", error.ToString());
    }

    private static string Show(object key) => Convert.ToString(key, CultureInfo.InvariantCulture) ?? "";

    private sealed record ExcelRecord(int RowNumber, object?[] Values);

    private sealed class DataErrorsException : Exception;

    /// <summary>Значение ячейки, которое не удалось разобрать; не равно ничему.</summary>
    private sealed class InvalidCell
    {
        public static readonly InvalidCell Instance = new();
        public override bool Equals(object? obj) => false;
        public override int GetHashCode() => 0;
    }
}
