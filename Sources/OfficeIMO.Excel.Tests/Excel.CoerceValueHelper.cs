using System.Globalization;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public class ExcelCoerceValueHelper
{
    [Fact]
    public void Coerce_NumberAndString()
    {
        var (numVal, numType) = CoerceValueHelper.Coerce(123, s => s);
        Assert.Equal(ExcelCellValueType.Number, numType);
        Assert.Equal("123", numVal);

        var (strVal, strType) = CoerceValueHelper.Coerce("Hello", s => "IDX");
        Assert.Equal(ExcelCellValueType.SharedString, strType);
        Assert.Equal("IDX", strVal);
    }

    [Fact]
    public void Coerce_LargeIntegers_PreservePrecision()
    {
        var (longValue, longType) = CoerceValueHelper.Coerce(long.MaxValue, s => s);
        Assert.Equal(ExcelCellValueType.SharedString, longType);
        Assert.Equal(long.MaxValue.ToString(CultureInfo.InvariantCulture), longValue);

        var (ulongValue, ulongType) = CoerceValueHelper.Coerce(ulong.MaxValue, s => s);
        Assert.Equal(ExcelCellValueType.SharedString, ulongType);
        Assert.Equal(ulong.MaxValue.ToString(CultureInfo.InvariantCulture), ulongValue);

        var (fifteenDigits, fifteenDigitsType) = CoerceValueHelper.Coerce(999_999_999_999_999L, s => s);
        Assert.Equal(ExcelCellValueType.Number, fifteenDigitsType);
        Assert.Equal("999999999999999", fifteenDigits);
    }

    [Fact]
    public void Coerce_StringLengthBoundary()
    {
        string? captured = null;
        string withinLimit = new('a', 32_767);

        var (cellValue, type) = CoerceValueHelper.Coerce(withinLimit, s =>
        {
            captured = s;
            return "IDX";
        });

        Assert.Equal(ExcelCellValueType.SharedString, type);
        Assert.Equal("IDX", cellValue);
        Assert.Equal(withinLimit, captured);

        string beyondLimit = new('b', 32_768);
        var exception = Assert.Throws<ArgumentException>(() => CoerceValueHelper.Coerce(beyondLimit, s => s));
        Assert.Equal("value", exception.ParamName);
    }

    [Fact]
    public void Coerce_NullAndDbNull_ReturnEmptyString()
    {
        var (nullValue, nullType) = CoerceValueHelper.Coerce(null, _ => throw new InvalidOperationException("Should not use shared strings"));
        Assert.Equal(ExcelCellValueType.String, nullType);
        Assert.Equal(string.Empty, nullValue);

        var (dbNullValue, dbNullType) = CoerceValueHelper.Coerce(DBNull.Value, _ => throw new InvalidOperationException("Should not use shared strings"));
        Assert.Equal(ExcelCellValueType.String, dbNullType);
        Assert.Equal(string.Empty, dbNullValue);
    }

    [Fact]
    public void Coerce_ReferenceTypes_UseSharedStrings()
    {
        (string value, ExcelCellValueType type, string captured) Execute(object input)
        {
            string? seen = null;
            var result = CoerceValueHelper.Coerce(input, s =>
            {
                seen = s;
                return "IDX";
            });

            return (result.cellValue, result.type, seen!);
        }

        var guid = Guid.NewGuid();
        var (guidValue, guidType, guidCaptured) = Execute(guid);
        Assert.Equal(ExcelCellValueType.SharedString, guidType);
        Assert.Equal("IDX", guidValue);
        Assert.Equal(guid.ToString(), guidCaptured);

        var (enumValue, enumType, enumCaptured) = Execute(DayOfWeek.Monday);
        Assert.Equal(ExcelCellValueType.SharedString, enumType);
        Assert.Equal("IDX", enumValue);
        Assert.Equal(DayOfWeek.Monday.ToString(), enumCaptured);

        var (charValue, charType, charCaptured) = Execute('X');
        Assert.Equal(ExcelCellValueType.SharedString, charType);
        Assert.Equal("IDX", charValue);
        Assert.Equal("X", charCaptured);

        var uri = new Uri("https://officeimo.net");
        var (uriValue, uriType, uriCaptured) = Execute(uri);
        Assert.Equal(ExcelCellValueType.SharedString, uriType);
        Assert.Equal("IDX", uriValue);
        Assert.Equal(uri.ToString(), uriCaptured);
    }

    [Fact]
    public void Coerce_DateTimeOffset_WritesRoundTripTextByDefault()
    {
        var offset = new DateTimeOffset(2024, 1, 2, 3, 4, 5, TimeSpan.FromHours(5));

        var (value, type) = CoerceValueHelper.Coerce(offset, s => s);

        Assert.Equal(ExcelCellValueType.SharedString, type);
        Assert.Equal("2024-01-02T03:04:05.0000000+05:00", value);
    }

    [Fact]
    public void Coerce_DateTimeOffset_AllowsCustomStrategy()
    {
        var offset = new DateTimeOffset(2024, 1, 2, 3, 4, 5, TimeSpan.FromHours(-3));
        double expected = offset.UtcDateTime.ToOADate();

        var (value, type) = CoerceValueHelper.Coerce(offset, _ => throw new InvalidOperationException("Should not use shared strings"), dto => dto.UtcDateTime);

        Assert.Equal(ExcelCellValueType.Number, type);
        Excel.AssertRoundTripNumericText(expected, value);
    }

#if NET6_0_OR_GREATER
    [Fact]
    public void Coerce_DateOnlyAndTimeOnly_AreNumeric()
    {
        var dateOnly = new DateOnly(2024, 3, 1);
        double expectedDate = dateOnly.ToDateTime(TimeOnly.MinValue).ToOADate();
        var (dateValue, dateType) = CoerceValueHelper.Coerce(dateOnly, s => s);
        Assert.Equal(ExcelCellValueType.Number, dateType);
        Excel.AssertRoundTripNumericText(expectedDate, dateValue);

        var timeOnly = new TimeOnly(13, 45, 30);
        double expectedTime = timeOnly.ToTimeSpan().TotalDays;
        var (timeValue, timeType) = CoerceValueHelper.Coerce(timeOnly, s => s);
        Assert.Equal(ExcelCellValueType.Number, timeType);
        Excel.AssertRoundTripNumericText(expectedTime, timeValue);
    }
#endif
}
