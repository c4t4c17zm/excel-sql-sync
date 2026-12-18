using ClosedXML.Excel;
using ExcelSqlSync.Core.Sql;

namespace ExcelSqlSync.Tests;

internal static class Col
{
    public static SqlColumnInfo Of(string type, int maxLength = 0, byte precision = 0, byte scale = 0, bool nullable = true) =>
        new("C", type, maxLength, precision, scale, nullable, false, false);

    public static XLCellValue Text(string s) => s;
    public static XLCellValue Num(double d) => d;
}
