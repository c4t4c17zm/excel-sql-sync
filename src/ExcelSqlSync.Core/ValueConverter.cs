using System.Globalization;
using ClosedXML.Excel;
using ExcelSqlSync.Core.Sql;

namespace ExcelSqlSync.Core;

/// <summary>
/// Приведение значений Excel и SQL к единому виду (string, long, decimal, double, bool, DateTime, Guid или null),
/// проверка ограничений колонки и сравнение значений.
/// </summary>
public static class ValueConverter
{
    private static readonly CultureInfo Ru = CultureInfo.GetCultureInfo("ru-RU");

    private static readonly string[] TrueWords = { "true", "1", "да", "yes", "истина", "y", "д", "+" };
    private static readonly string[] FalseWords = { "false", "0", "нет", "no", "ложь", "n", "н", "-" };

    /// <summary>Преобразует значение ячейки Excel к типу колонки SQL. При ошибке возвращает текст ошибки.</summary>
    public static bool TryFromExcel(XLCellValue cell, SqlColumnInfo column, out object? value, out string? error)
    {
        value = null;
        error = null;

        if (cell.IsError)
        {
            error = $"в ячейке ошибка формулы {cell.GetError()}";
            return false;
        }

        if (cell.IsBlank || (cell.IsText && string.IsNullOrWhiteSpace(cell.GetText())))
            return CheckConstraints(null, column, out error);

        try
        {
            value = column.Kind switch
            {
                ValueKind.Text => ToText(cell),
                ValueKind.Integer => ToInteger(cell),
                ValueKind.Decimal => ToDecimal(cell),
                ValueKind.Float => ToDouble(cell),
                ValueKind.Boolean => ToBoolean(cell),
                ValueKind.Date => ToDateTime(cell).Date,
                ValueKind.DateTime => ToDateTime(cell),
                ValueKind.Guid => Guid.Parse(cell.ToString(CultureInfo.InvariantCulture).Trim()),
                _ => throw new FormatException($"тип {column.TypeName} не поддерживается")
            };
        }
        catch (Exception ex) when (ex is FormatException or OverflowException or InvalidCastException or ArgumentException)
        {
            error = $"значение «{cell.ToString(CultureInfo.InvariantCulture)}» нельзя преобразовать в {column.TypeName}" +
                    (ex is OverflowException ? " (слишком большое число)" : "");
            value = null;
            return false;
        }

        value = Normalize(value, column);
        return CheckConstraints(value, column, out error);
    }

    /// <summary>Приводит значение, прочитанное из SqlDataReader, к единому виду.</summary>
    public static object? FromSql(object? raw, SqlColumnInfo column)
    {
        if (raw is null or DBNull) return null;
        object value = column.Kind switch
        {
            ValueKind.Integer => Convert.ToInt64(raw, CultureInfo.InvariantCulture),
            ValueKind.Decimal => Convert.ToDecimal(raw, CultureInfo.InvariantCulture),
            ValueKind.Float => Convert.ToDouble(raw, CultureInfo.InvariantCulture),
            ValueKind.Boolean => Convert.ToBoolean(raw, CultureInfo.InvariantCulture),
            ValueKind.Date => ((DateTime)raw).Date,
            ValueKind.DateTime => (DateTime)raw,
            ValueKind.Guid => (Guid)raw,
            _ => Convert.ToString(raw, CultureInfo.InvariantCulture) ?? ""
        };
        return Normalize(value, column);
    }

    /// <summary>Значение для SqlParameter нужного типа.</summary>
    public static object? ToSqlParameter(object? value, SqlColumnInfo column) => value switch
    {
        null => null,
        long l => column.TypeName switch
        {
            "tinyint" => (object)checked((byte)l),
            "smallint" => checked((short)l),
            "int" => checked((int)l),
            _ => l
        },
        double d when column.TypeName == "real" => (float)d,
        _ => value
    };

    /// <summary>Сравнение двух значений одной колонки с учётом точности типа.</summary>
    public static bool AreEqual(object? a, object? b, SqlColumnInfo column)
    {
        if (a is null || b is null) return a is null && b is null;
        return (a, b) switch
        {
            (string x, string y) => string.Equals(x, y, StringComparison.Ordinal),
            (decimal x, decimal y) => x == y,
            (double x, double y) => Math.Abs(x - y) <= 1e-9 * Math.Max(1, Math.Max(Math.Abs(x), Math.Abs(y))),
            // datetime в SQL Server хранит время с шагом ~3 мс, поэтому сравниваем с допуском.
            (DateTime x, DateTime y) => Math.Abs((x - y).TotalMilliseconds) < (column.TypeName == "smalldatetime" ? 60_000 : 4),
            _ => a.Equals(b)
        };
    }

    /// <summary>Сравнение ключей: строки — без учёта регистра и пробелов по краям (как в типичной collation SQL Server).</summary>
    public static IEqualityComparer<object> KeyComparer { get; } = new KeyEqualityComparer();

    private static object Normalize(object value, SqlColumnInfo column) => value switch
    {
        decimal d when column.TypeName is "decimal" or "numeric" => Math.Round(d, column.Scale, MidpointRounding.AwayFromZero),
        decimal d when column.TypeName is "money" or "smallmoney" => Math.Round(d, 4, MidpointRounding.AwayFromZero),
        double d when column.TypeName == "real" => (double)(float)d,
        DateTime dt when column.TypeName == "smalldatetime" => new DateTime(dt.Year, dt.Month, dt.Day, dt.Hour, dt.Minute, 0),
        _ => value
    };

    private static bool CheckConstraints(object? value, SqlColumnInfo column, out string? error)
    {
        error = null;
        if (value is null)
        {
            if (!column.IsNullable) error = "пустое значение в обязательной колонке";
            return error is null;
        }

        switch (value)
        {
            case string s when column.CharLength > 0 && s.Length > column.CharLength:
                error = $"строка длиной {s.Length} превышает максимум {column.CharLength}";
                break;
            case long l when !FitsInteger(l, column.TypeName):
                error = $"число {l} вне диапазона типа {column.TypeName}";
                break;
            case decimal d when column.TypeName is "decimal" or "numeric" && DigitsBeforePoint(d) > column.Precision - column.Scale:
                error = $"число {d.ToString(CultureInfo.InvariantCulture)} не помещается в decimal({column.Precision},{column.Scale})";
                break;
            case DateTime dt when column.TypeName == "datetime" && dt.Year < 1753:
                error = "дата раньше 1753 года не поддерживается типом datetime";
                break;
            case DateTime dt when column.TypeName == "smalldatetime" && (dt.Year < 1900 || dt.Year > 2079):
                error = "дата вне диапазона smalldatetime (1900–2079)";
                break;
        }
        return error is null;
    }

    private static bool FitsInteger(long v, string type) => type switch
    {
        "tinyint" => v is >= byte.MinValue and <= byte.MaxValue,
        "smallint" => v is >= short.MinValue and <= short.MaxValue,
        "int" => v is >= int.MinValue and <= int.MaxValue,
        _ => true
    };

    private static int DigitsBeforePoint(decimal d)
    {
        d = Math.Abs(Math.Truncate(d));
        var digits = 0;
        while (d >= 1) { d = Math.Truncate(d / 10); digits++; }
        return digits;
    }

    private static string ToText(XLCellValue cell)
    {
        if (cell.IsText) return cell.GetText();
        if (cell.IsNumber) return cell.GetNumber().ToString("0.###############", CultureInfo.InvariantCulture);
        if (cell.IsBoolean) return cell.GetBoolean() ? "true" : "false";
        if (cell.IsDateTime)
        {
            var dt = cell.GetDateTime();
            return dt.TimeOfDay == TimeSpan.Zero
                ? dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                : dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        }
        return cell.ToString(CultureInfo.InvariantCulture);
    }

    private static long ToInteger(XLCellValue cell)
    {
        if (cell.IsNumber)
        {
            var n = cell.GetNumber();
            if (Math.Abs(n % 1) > 1e-9) throw new FormatException("дробное число");
            return checked((long)Math.Round(n));
        }
        if (cell.IsBoolean) return cell.GetBoolean() ? 1 : 0;
        var text = CleanNumber(cell.GetText());
        if (long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var l)) return l;
        throw new FormatException();
    }

    private static decimal ToDecimal(XLCellValue cell)
    {
        if (cell.IsNumber) return Convert.ToDecimal(cell.GetNumber());
        if (cell.IsText &&
            decimal.TryParse(NormalizeNumber(cell.GetText()), NumberStyles.Float, CultureInfo.InvariantCulture, out var d))
            return d;
        throw new FormatException();
    }

    private static double ToDouble(XLCellValue cell)
    {
        if (cell.IsNumber) return cell.GetNumber();
        if (cell.IsText &&
            double.TryParse(NormalizeNumber(cell.GetText()), NumberStyles.Float, CultureInfo.InvariantCulture, out var d))
            return d;
        throw new FormatException();
    }

    private static bool ToBoolean(XLCellValue cell)
    {
        if (cell.IsBoolean) return cell.GetBoolean();
        if (cell.IsNumber) return cell.GetNumber() switch { 0 => false, 1 => true, _ => throw new FormatException() };
        var text = cell.GetText().Trim().ToLowerInvariant();
        if (TrueWords.Contains(text)) return true;
        if (FalseWords.Contains(text)) return false;
        throw new FormatException();
    }

    private static DateTime ToDateTime(XLCellValue cell)
    {
        if (cell.IsDateTime) return cell.GetDateTime();
        if (cell.IsNumber) return DateTime.FromOADate(cell.GetNumber());
        var text = cell.GetText().Trim();
        if (DateTime.TryParse(text, Ru, DateTimeStyles.None, out var dt)) return dt;
        if (DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt)) return dt;
        throw new FormatException();
    }

    /// <summary>
    /// Приводит число, записанное текстом, к виду с точкой: "1 234,50" → "1234.50", "1,234.50" → "1234.50",
    /// "12,5" → "12.5". Если есть и точка, и запятая, десятичным разделителем считается последний символ.
    /// </summary>
    public static string NormalizeNumber(string text)
    {
        var s = CleanNumber(text);
        var lastComma = s.LastIndexOf(',');
        var lastDot = s.LastIndexOf('.');
        if (lastComma >= 0 && lastDot >= 0)
        {
            var thousands = lastComma > lastDot ? "." : ",";
            s = s.Replace(thousands, "").Replace(',', '.');
        }
        else if (lastComma >= 0)
        {
            // "1,234,567" — разделители тысяч; "12,5" — десятичная запятая.
            s = s.Count(c => c == ',') > 1 ? s.Replace(",", "") : s.Replace(',', '.');
        }
        else if (s.Count(c => c == '.') > 1)
        {
            s = s.Replace(".", ""); // "1.234.567"
        }
        return s;
    }

    /// <summary>Убирает пробелы-разделители тысяч ("1 234,50" → "1234,50").</summary>
    private static string CleanNumber(string text) =>
        text.Trim().Replace("\u00A0", "").Replace("\u202F", "").Replace(" ", "");

    private sealed class KeyEqualityComparer : IEqualityComparer<object>
    {
        public new bool Equals(object? x, object? y) => (x, y) switch
        {
            (string a, string b) => string.Equals(a.Trim(), b.Trim(), StringComparison.OrdinalIgnoreCase),
            _ => object.Equals(x, y)
        };

        public int GetHashCode(object obj) => obj is string s
            ? StringComparer.OrdinalIgnoreCase.GetHashCode(s.Trim())
            : obj.GetHashCode();
    }
}
