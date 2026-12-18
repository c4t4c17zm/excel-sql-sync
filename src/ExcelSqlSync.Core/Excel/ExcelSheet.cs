using ClosedXML.Excel;
using ExcelSqlSync.Core.Sql;

namespace ExcelSqlSync.Core.Excel;

/// <summary>
/// Лист Excel, открытый для синхронизации. Книга читается в память, изменения сохраняются
/// во временный файл и подменяют исходный только после успешного коммита в SQL.
/// </summary>
public sealed class ExcelSheet : IDisposable
{
    private readonly XLWorkbook _workbook;
    private readonly IXLWorksheet _sheet;
    private readonly Dictionary<string, int> _headers;
    private int _lastRow;

    private ExcelSheet(string path, XLWorkbook workbook, IXLWorksheet sheet, int headerRow, bool isNew)
    {
        FilePath = path;
        _workbook = workbook;
        _sheet = sheet;
        HeaderRow = headerRow;
        IsNew = isNew;
        _headers = ReadHeaders();
        _lastRow = Math.Max(headerRow, sheet.LastRowUsed()?.RowNumber() ?? headerRow);
    }

    public string FilePath { get; }
    public int HeaderRow { get; }
    public bool IsNew { get; }
    public string SheetName => _sheet.Name;
    public bool IsModified { get; private set; }
    public IReadOnlyCollection<string> Headers => _headers.Keys;

    /// <summary>Открывает книгу. Если файла нет и <paramref name="createIfMissing"/> = true, создаёт новую книгу в памяти.</summary>
    public static ExcelSheet Open(string path, string? sheetName, int headerRow, bool createIfMissing)
    {
        var ext = Path.GetExtension(path).ToLowerInvariant();
        if (ext is not (".xlsx" or ".xlsm"))
            throw new SyncException($"Поддерживаются только файлы .xlsx и .xlsm (указан «{ext}»). Сохраните файл в формате .xlsx.");

        if (!File.Exists(path))
        {
            if (!createIfMissing) throw new SyncException($"Файл Excel не найден: {path}");
            var wb = new XLWorkbook();
            var ws = wb.AddWorksheet(string.IsNullOrWhiteSpace(sheetName) ? "Данные" : sheetName.Trim());
            return new ExcelSheet(path, wb, ws, headerRow, isNew: true);
        }

        XLWorkbook workbook;
        try
        {
            // FileShare.ReadWrite позволяет прочитать файл, даже если он открыт в Excel.
            using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            var ms = new MemoryStream();
            fs.CopyTo(ms);
            ms.Position = 0;
            workbook = new XLWorkbook(ms);
        }
        catch (IOException ex)
        {
            throw new SyncException($"Не удалось прочитать файл Excel «{path}»: {ex.Message}", ex);
        }
        catch (Exception ex) when (ex is InvalidDataException or FormatException or ArgumentException
                                       or InvalidOperationException or NotSupportedException)
        {
            throw new SyncException($"Файл «{path}» повреждён или не является книгой Excel: {ex.Message}", ex);
        }

        IXLWorksheet sheet;
        if (string.IsNullOrWhiteSpace(sheetName))
        {
            sheet = workbook.Worksheets.First();
        }
        else if (!workbook.TryGetWorksheet(sheetName.Trim(), out sheet))
        {
            var names = string.Join(", ", workbook.Worksheets.Select(w => w.Name));
            workbook.Dispose();
            throw new SyncException($"Лист «{sheetName}» не найден. Листы в книге: {names}.");
        }

        return new ExcelSheet(path, workbook, sheet, headerRow, isNew: false);
    }

    /// <summary>Список листов и заголовков для окна настроек.</summary>
    public static IReadOnlyList<string> ListWorksheets(string path)
    {
        using var sheet = Open(path, null, 1, createIfMissing: false);
        return sheet._workbook.Worksheets.Select(w => w.Name).ToList();
    }

    public static IReadOnlyList<string> ListHeaders(string path, string? sheetName, int headerRow)
    {
        using var sheet = Open(path, sheetName, headerRow, createIfMissing: false);
        return sheet._headers.OrderBy(h => h.Value).Select(h => h.Key).ToList();
    }

    public int? FindColumn(string header) =>
        _headers.TryGetValue(header.Trim(), out var col) ? col : null;

    /// <summary>Возвращает номер колонки, при необходимости дописывая заголовок справа.</summary>
    public int EnsureColumn(string header)
    {
        if (FindColumn(header) is { } existing) return existing;
        var col = (_headers.Count == 0 ? 0 : _headers.Values.Max()) + 1;
        var cell = _sheet.Cell(HeaderRow, col);
        cell.Value = header.Trim();
        cell.Style.Font.Bold = true;
        _headers[header.Trim()] = col;
        IsModified = true;
        return col;
    }

    /// <summary>Строки данных под заголовком. Полностью пустые (в нужных колонках) строки пропускаются.</summary>
    public IEnumerable<(int RowNumber, XLCellValue[] Values)> ReadRows(IReadOnlyList<int> columns)
    {
        for (var r = HeaderRow + 1; r <= _lastRow; r++)
        {
            var values = new XLCellValue[columns.Count];
            var empty = true;
            for (var i = 0; i < columns.Count; i++)
            {
                values[i] = _sheet.Cell(r, columns[i]).Value;
                if (!(values[i].IsBlank || (values[i].IsText && string.IsNullOrWhiteSpace(values[i].GetText()))))
                    empty = false;
            }
            if (!empty) yield return (r, values);
        }
    }

    /// <summary>Добавляет строку после последней заполненной и возвращает её номер. Формат копируется со строки выше.</summary>
    public int AppendRow()
    {
        _lastRow++;
        IsModified = true;
        return _lastRow;
    }

    public void SetValue(int row, int col, object? value, SqlColumnInfo column)
    {
        var cell = _sheet.Cell(row, col);
        if (row > HeaderRow + 1 && cell.IsEmpty())
        {
            var above = _sheet.Cell(row - 1, col);
            cell.Style = above.Style;
        }

        switch (value)
        {
            case null: cell.Value = Blank.Value; break;
            case string s: cell.Value = s; break;
            case long l: cell.Value = l; break;
            case decimal d: cell.Value = d; break;
            case double d: cell.Value = d; break;
            case bool b: cell.Value = b; break;
            case Guid g: cell.Value = g.ToString(); break;
            case DateTime dt:
                cell.Value = dt;
                if (!cell.Style.NumberFormat.Format.Contains('y', StringComparison.OrdinalIgnoreCase) &&
                    cell.Style.NumberFormat.NumberFormatId is not (14 or 15 or 16 or 17 or 22))
                {
                    cell.Style.NumberFormat.Format = column.Kind == ValueKind.Date ? "dd.MM.yyyy" : "dd.MM.yyyy HH:mm:ss";
                }
                break;
            default: cell.Value = value.ToString(); break;
        }
        IsModified = true;
    }

    /// <summary>Сохраняет книгу во временный файл рядом с исходным и возвращает его путь.</summary>
    public string SaveToTemp()
    {
        if (IsNew) _sheet.Columns().AdjustToContents();
        var dir = Path.GetDirectoryName(Path.GetFullPath(FilePath))!;
        Directory.CreateDirectory(dir);
        var tmp = Path.Combine(dir, $"~{Path.GetFileNameWithoutExtension(FilePath)}.{Guid.NewGuid():N}{Path.GetExtension(FilePath)}");
        try
        {
            _workbook.SaveAs(tmp);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            TryDelete(tmp);
            throw new SyncException($"Не удалось сохранить файл Excel: {ex.Message}", ex);
        }
        return tmp;
    }

    /// <summary>Проверяет, что исходный файл можно перезаписать (не открыт в Excel).</summary>
    public void EnsureWritable()
    {
        if (!File.Exists(FilePath)) return;
        try
        {
            using var _ = new FileStream(FilePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        }
        catch (IOException ex)
        {
            throw new SyncException($"Файл «{Path.GetFileName(FilePath)}» открыт в другой программе. Закройте его и повторите. ({ex.Message})", ex);
        }
        catch (UnauthorizedAccessException ex)
        {
            throw new SyncException($"Нет прав на запись файла «{FilePath}».", ex);
        }
    }

    public void ReplaceOriginal(string tempPath) => File.Move(tempPath, FilePath, overwrite: true);

    public static void TryDelete(string path)
    {
        try { if (File.Exists(path)) File.Delete(path); } catch { /* временный файл не критичен */ }
    }

    public void Dispose() => _workbook.Dispose();

    private Dictionary<string, int> ReadHeaders()
    {
        var headers = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var row = _sheet.Row(HeaderRow);
        var lastCol = row.LastCellUsed()?.Address.ColumnNumber ?? 0;
        for (var c = 1; c <= lastCol; c++)
        {
            var text = row.Cell(c).GetFormattedString().Trim();
            if (text.Length > 0 && !headers.ContainsKey(text)) headers[text] = c;
        }
        return headers;
    }
}
