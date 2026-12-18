using ClosedXML.Excel;
using ExcelSqlSync.Core;

namespace ExcelSqlSync.Tests;

public class ValueConverterTests
{
    [Theory]
    [InlineData("1 234,50", 1234.50)]
    [InlineData("1234.5", 1234.5)]
    [InlineData("1,234.50", 1234.50)]
    [InlineData("1.234,50", 1234.50)]
    [InlineData("12,5", 12.5)]
    [InlineData("-7", -7)]
    public void Decimal_text_is_parsed_in_russian_and_invariant_formats(string text, double expected)
    {
        var ok = ValueConverter.TryFromExcel(text, Col.Of("decimal", precision: 10, scale: 2), out var value, out _);
        Assert.True(ok);
        Assert.Equal((decimal)expected, value);
    }

    [Fact]
    public void Decimal_is_rounded_to_column_scale()
    {
        ValueConverter.TryFromExcel(Col.Num(10.005), Col.Of("decimal", precision: 10, scale: 2), out var value, out _);
        Assert.Equal(10.01m, value);
    }

    [Fact]
    public void Decimal_overflowing_precision_is_an_error()
    {
        var ok = ValueConverter.TryFromExcel(Col.Num(123456), Col.Of("decimal", precision: 5, scale: 2), out _, out var error);
        Assert.False(ok);
        Assert.Contains("decimal(5,2)", error);
    }

    [Fact]
    public void Not_a_number_is_an_error()
    {
        var ok = ValueConverter.TryFromExcel("по запросу", Col.Of("int"), out _, out var error);
        Assert.False(ok);
        Assert.Contains("по запросу", error);
    }

    [Fact]
    public void Fractional_number_into_int_is_an_error()
    {
        Assert.False(ValueConverter.TryFromExcel(Col.Num(1.5), Col.Of("int"), out _, out _));
    }

    [Fact]
    public void Int_out_of_range_is_an_error()
    {
        Assert.False(ValueConverter.TryFromExcel(Col.Num(300), Col.Of("tinyint"), out _, out _));
        Assert.True(ValueConverter.TryFromExcel(Col.Num(255), Col.Of("tinyint"), out var v, out _));
        Assert.Equal(255L, v);
    }

    [Theory]
    [InlineData("да", true)]
    [InlineData("Нет", false)]
    [InlineData("TRUE", true)]
    [InlineData("0", false)]
    public void Boolean_words_are_understood(string text, bool expected)
    {
        Assert.True(ValueConverter.TryFromExcel(text, Col.Of("bit"), out var value, out _));
        Assert.Equal(expected, value);
    }

    [Fact]
    public void Date_text_in_russian_format_is_parsed()
    {
        Assert.True(ValueConverter.TryFromExcel("15.12.2026", Col.Of("date"), out var value, out _));
        Assert.Equal(new DateTime(2026, 12, 15), value);
    }

    [Fact]
    public void Excel_date_drops_time_for_date_column()
    {
        Assert.True(ValueConverter.TryFromExcel(new DateTime(2026, 1, 2, 13, 45, 0), Col.Of("date"), out var value, out _));
        Assert.Equal(new DateTime(2026, 1, 2), value);
    }

    [Fact]
    public void Empty_cell_in_not_null_column_is_an_error()
    {
        Assert.False(ValueConverter.TryFromExcel(Blank.Value, Col.Of("nvarchar", 100, nullable: false), out _, out var error));
        Assert.Contains("обязательной", error);
        Assert.True(ValueConverter.TryFromExcel("  ", Col.Of("nvarchar", 100), out var v, out _));
        Assert.Null(v);
    }

    [Fact]
    public void Too_long_string_is_an_error()
    {
        // nvarchar(5) => max_length = 10 байт
        Assert.False(ValueConverter.TryFromExcel("123456", Col.Of("nvarchar", 10), out _, out var error));
        Assert.Contains("превышает", error);
    }

    [Fact]
    public void Number_in_text_column_has_no_trailing_zeros()
    {
        ValueConverter.TryFromExcel(Col.Num(1001), Col.Of("nvarchar", -1), out var value, out _);
        Assert.Equal("1001", value);
    }

    [Fact]
    public void Formula_error_is_reported()
    {
        Assert.False(ValueConverter.TryFromExcel(XLError.DivisionByZero, Col.Of("int"), out _, out var error));
        Assert.Contains("формулы", error);
    }

    [Fact]
    public void Keys_are_compared_case_insensitively_and_trimmed()
    {
        var set = new HashSet<object>(ValueConverter.KeyComparer) { "A-1002" };
        Assert.Contains("a-1002 ", set);
    }

    [Fact]
    public void Datetime_values_are_equal_within_sql_server_precision()
    {
        var a = new DateTime(2026, 1, 1, 10, 0, 0, 1);
        var b = new DateTime(2026, 1, 1, 10, 0, 0, 3);
        Assert.True(ValueConverter.AreEqual(a, b, Col.Of("datetime")));
        Assert.False(ValueConverter.AreEqual(a, b.AddSeconds(1), Col.Of("datetime")));
    }

    [Fact]
    public void Decimals_with_different_scale_are_equal()
    {
        Assert.True(ValueConverter.AreEqual(12.5m, 12.50m, Col.Of("decimal", precision: 10, scale: 2)));
    }
}
