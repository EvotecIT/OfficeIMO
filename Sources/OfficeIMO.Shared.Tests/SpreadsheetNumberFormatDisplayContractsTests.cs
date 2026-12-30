using System.Globalization;
using OfficeIMO.Spreadsheet;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public class SpreadsheetNumberFormatDisplayContractsTests {
    [Theory]
    [InlineData("en-IN", 1234567d, "#,##0", "12,34,567")]
    [InlineData("en-IN", 4567d, "#,##0000000", "00,04,567")]
    [InlineData("de-DE", 0.5d, "h:mm AM/PM", "12:00 PM")]
    [InlineData("zh-CN", 0.5d, "h:mm AM/PM", "12:00 PM")]
    [InlineData("zh-CN", 0.5d, "h:mm A/P", "12:00 P")]
    [InlineData("", 0.5d, "h:mm AM/PM", "12:00 PM")]
    public void GroupSizesAndDayPeriodsComeFromTheCulture(string culture, double value, string format, string expected) {
        Assert.Equal(expected, format[0] == 'h'
            ? SpreadsheetNumberFormatDisplay.FormatSerialValue(value, format, CultureInfo.GetCultureInfo(culture))
            : SpreadsheetNumberFormatDisplay.FormatNumericValue(value, format, CultureInfo.GetCultureInfo(culture)));
    }

    [Theory]
    [InlineData("nl-NL", "1,23E+03")]
    [InlineData("en-US", "1.23E+03")]
    public void ScientificPayloadUsesProviderWithoutReplacingLiteralPunctuation(string culture, string expected) {
        Assert.Equal(".," + expected + ",.", SpreadsheetNumberFormatDisplay.FormatNumericValue(
            1234d, "\".,\"0.00E+00\",.\"", CultureInfo.GetCultureInfo(culture)));
    }

    [Theory]
    [InlineData("0.0#", "nl-NL", "12,5")]
    [InlineData("000.0#", "nl-NL", "012,5")]
    [InlineData("#,##0.00", "en-US", "12.50")]
    public void OptionalPrecisionAndIntegerPaddingUseProviderSeparators(string format, string culture, string expected) {
        Assert.Equal(expected, SpreadsheetNumberFormatDisplay.FormatNumericValue(12.5, format, CultureInfo.GetCultureInfo(culture)));
    }

    [Theory]
    [InlineData("0;0;0;[Unknown]@", "[Unknown]abc")]
    [InlineData("0;0;0;[ColorUnknown]@", "[ColorUnknown]abc")]
    [InlineData("0;0;0;\"@;\"@", "@;abc")]
    public void TextSectionRetainsUnknownSyntaxAndQuotedPlaceholders(string format, string expected) {
        Assert.Equal(expected, SpreadsheetNumberFormatDisplay.FormatTextValue("abc", format));
    }

    [Theory]
    [InlineData(0d, "-")]
    [InlineData(2d, "2.00")]
    public void AccountingZeroSectionPrintsItsDashWithoutDigits(double value, string expected) {
        Assert.Equal(expected, SpreadsheetNumberFormatDisplay.FormatNumericValue(
            value, "0.00;-0.00;_(* \"-\"??_)", CultureInfo.InvariantCulture).Trim());
    }

    [Theory]
    [InlineData(1.005, "0.00", "1.01")]
    [InlineData(2.675, "0.00", "2.68")]
    [InlineData(-1.005, "0.00", "-1.01")]
    [InlineData(1.004, "0.00", "1.00")]
    public void DecimalMidpointsRoundAwayFromZeroAsSpreadsheetsShowThem(double value, string format, string expected) {
        Assert.Equal(expected, SpreadsheetNumberFormatDisplay.FormatNumericValue(value, format, CultureInfo.InvariantCulture));
    }

    [Theory]
    [InlineData(123456789d, "000-00-0000", "123-45-6789")]
    [InlineData(5551234567d, "(000) 000-0000", "(555) 123-4567")]
    [InlineData(-1234.56, "0\\ 000.0\"-\"0", "-1 234.5-6")]
    [InlineData(12d, "###-####", "-12")]
    [InlineData(0d, "##-##", "-")]
    [InlineData(1234d, "#,##0.00", "1,234.00")]
    public void LiteralsBetweenDigitPlaceholdersKeepTheirPlace(double value, string format, string expected) {
        Assert.Equal(expected, SpreadsheetNumberFormatDisplay.FormatNumericValue(value, format, CultureInfo.InvariantCulture));
        Assert.Equal(expected, SpreadsheetNumberFormatDisplay.NumericSectionPlan.Compile(format).Format(value, 0, CultureInfo.InvariantCulture));
    }

    [Fact]
    public void FractionalSecondTimeFormatsStayTimes() {
        Assert.Equal("12:00:00.00", SpreadsheetNumberFormatDisplay.FormatSerialValue(0.5, "hh:mm:ss.00"));
        Assert.Equal("00:00:01", SpreadsheetNumberFormatDisplay.FormatSerialValue(46027 + 1.4996 / 86400, "hh:mm:ss"));
        Assert.Equal("0.50", SpreadsheetNumberFormatDisplay.FormatSerialValue(0.5, "0.00"));
    }

    [Theory]
    [InlineData(-1d)]
    [InlineData(2958465.9999999995)]
    public void DateSerialsOutsideTheDateSystemShowTheInvalidDateMarker(double serial) {
        Assert.Equal("#####", SpreadsheetNumberFormatDisplay.FormatSerialValue(serial, "yyyy-mm-dd"));
    }

    // Office counts from day zero, 0 January 1900.
    [Theory]
    [InlineData(0d, "m/d/yyyy", "1/0/1900")]
    [InlineData(0d, "dd mmm yy", "00 Jan 00")]
    [InlineData(0.75, "d/m/yyyy hh:mm", "0/1/1900 18:00")]
    [InlineData(1d, "m/d/yyyy", "1/1/1900")]
    public void DayZeroIsShownAsTheDayBeforeTheFirst(double serial, string format, string expected) {
        Assert.Equal(expected, SpreadsheetNumberFormatDisplay.FormatSerialValue(serial, format));
    }

    [Fact]
    public void TheLastSerialOfTheDateSystemIsStillADate() {
        Assert.Equal("9999-12-31", SpreadsheetNumberFormatDisplay.FormatSerialValue(2958465d, "yyyy-mm-dd"));
    }
}
