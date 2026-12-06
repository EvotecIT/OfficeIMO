using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Excel;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Excel;

public static partial class ReportExcelExtensions {
    private static readonly Regex ShortDate = new(@"\A(?:(?:d{1,2}|M{1,2}|y{1,4})[./ -]){2}(?:d{1,2}|M{1,2}|y{1,4})\z",
        RegexOptions.CultureInvariant);

    private static void WriteCellValue(ExcelCell cell, PlacedReportText text, CultureInfo culture, string location) {
        // Strings in a composed textbox are already formatted once by the report evaluator.
        switch (text.ScalarValue) {
            case byte or sbyte or short or ushort or int or uint or long or ulong or float or double or decimal:
                if (!CanWriteExcelNumber(text.ScalarValue)) throw UnrepresentableExcelNumber(location);
                string? numberFormat = GetNumberFormat(text.ScalarValue, text.ScalarFormat, culture, location);
                if (text.ScalarDisplaySuppressed) {
                    // This cell is zero. Keep its scalar and use an empty display section for zero.
                    string positive = numberFormat ?? "0";
                    numberFormat = positive + ";-" + positive + ";";
                } else if (text.NumberCulture is { } authored && numberFormat is not null) {
                    var target = culture.NumberFormat;
                    var source = authored.NumberFormat;
                    if ((numberFormat.IndexOf(',') >= 0 && target.NumberGroupSeparator != source.NumberGroupSeparator)
                        || (numberFormat.IndexOf('.') >= 0 && target.NumberDecimalSeparator != source.NumberDecimalSeparator)) {
                        throw LayoutError(location, "The field's separators differ from the worksheet locale. Excel uses one set of numeric separators for the workbook.");
                    }
                }
                cell.SetValue(text.ScalarValue);
                if (numberFormat is not null) cell.SetNumberFormat(numberFormat);
                VerifyScalarDisplay(cell, text, culture, location);
                break;
            case DateTime date:
                if (date.Year < 1900 || date.Ticks % TimeSpan.TicksPerMillisecond != 0) {
                    throw LayoutError(location, "The date is outside Excel's display range or has sub-millisecond precision.");
                }
                string dateFormat = GetDateFormat(text.ScalarFormat, culture, location);
                if (text.AppendTwelveHourClock) dateFormat += "  h:mm:ss AM/PM";
                cell.SetValue(date).SetNumberFormat(dateFormat);
                VerifyScalarDisplay(cell, text, culture, location);
                break;
            case TimeSpan time when text.ScalarFormat is @"h\:mm" or @"hh\:mm":
                if (time < TimeSpan.Zero || time >= TimeSpan.FromDays(1) || time.Ticks % TimeSpan.TicksPerMillisecond != 0) {
                    throw LayoutError(location, "The time of day is outside Excel's display range or has sub-millisecond precision.");
                }
                string timeFormat = text.ScalarFormat == @"h\:mm" ? "h\":\"mm" : "hh\":\"mm";
                cell.SetValue(time).SetNumberFormat(timeFormat);
                VerifyScalarDisplay(cell, text, culture, location);
                break;
            case bool value when text.ScalarFormat is null:
                cell.SetValue(value);
                break;
            default:
                cell.SetValue(text.Value);
                break;
        }
    }

    private static void VerifyScalarDisplay(ExcelCell cell, PlacedReportText text, CultureInfo culture, string location) {
        if (!string.Equals(cell.GetFormattedText(culture), text.Value, StringComparison.Ordinal)) {
            throw LayoutError(location, "Excel's number format changes the prepared textbox value.");
        }
    }

    private static string? GetNumberFormat(object value, string? reportFormat, CultureInfo culture, string location) {
        const string currency = "$#,##0.00;($#,##0.00)";
        const string percentagePoints = @"#,##0.00\%";
        bool digitsOnly = reportFormat is "0;0" or "#,##0;#,##0";
        NumberFormatInfo format = culture.NumberFormat;
        NumberFormatInfo standard = CultureInfo.GetCultureInfo(culture.Name).NumberFormat;
        bool grouped = reportFormat is currency or "#,##0;#,##0" or percentagePoints || reportFormat?.StartsWith("N", StringComparison.Ordinal) == true;
        int[] groups = grouped ? format.NumberGroupSizes : Array.Empty<int>();
        if ((!digitsOnly && format.NegativeSign != "-") || format.NumberDecimalSeparator != standard.NumberDecimalSeparator
            || (grouped && (groups.Length != 1 || groups[0] != 3 || format.NumberGroupSeparator != standard.NumberGroupSeparator))
            || (grouped && !digitsOnly && reportFormat != currency && format.NumberNegativePattern != 1)) {
            throw LayoutError(location, "The report's numeric separators, grouping or negative sign have no qualified Excel mapping.");
        }
        if (reportFormat is null) {
            int scale = value is decimal amount ? (decimal.GetBits(amount)[3] >> 16) & 0xFF : 0;
            return scale == 0 ? null : "0." + new string('0', scale);
        }
        if (digitsOnly || reportFormat is "0" or currency) return reportFormat;
        if (reportFormat == percentagePoints) return "#,##0.00\"%\"";
        if (reportFormat.Length > 1 && reportFormat[0] is 'F' or 'N'
            && int.TryParse(reportFormat.Substring(1), NumberStyles.None, CultureInfo.InvariantCulture, out int precision)
            && precision <= 30) {
            string integer = reportFormat[0] == 'N' ? "#,##0" : "0";
            return precision == 0 ? integer : integer + "." + new string('0', precision);
        }
        throw LayoutError(location, $"The number format '{reportFormat}' has no qualified Excel mapping.");
    }

    private static string GetDateFormat(string? reportFormat, CultureInfo culture, string location) {
        if (reportFormat == "MM'/'dd'/'yyyy") return "mm\"/\"dd\"/\"yyyy";
        if (reportFormat == ReportCrossTab.CalendarMonthDateFormat) return "m\"/\"yyyy";
        if (reportFormat is null or "d") {
            DateTimeFormatInfo format = culture.DateTimeFormat;
            string date = format.ShortDatePattern.Replace("/", format.DateSeparator);
            if (format.Calendar is GregorianCalendar && ShortDate.IsMatch(date)) {
                // Quoted separators retain the prepared date punctuation in Excel on other locales.
                string excelDate = string.Concat(date.ToLowerInvariant().Select(character =>
                    character is 'd' or 'm' or 'y' ? character.ToString() : "\"" + character + "\""));
                if (reportFormat == "d") return excelDate;
                if (format.LongTimePattern == "HH:mm:ss" && format.TimeSeparator == ":") return excelDate + " hh:mm:ss";
                if (format.LongTimePattern == "h:mm:ss tt" && format.TimeSeparator == ":"
                    && format.AMDesignator == "AM" && format.PMDesignator == "PM") return excelDate + " h:mm:ss AM/PM";
            }
        }
        throw LayoutError(location, $"The date format '{reportFormat ?? "G"}' has no qualified Excel mapping.");
    }
}
