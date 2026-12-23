using System.Globalization;
using OfficeIMO.Internal;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.IWork;

public sealed partial class IWorkTableCell {
    // Text-only document tables use the same numeric engine as spreadsheet views.
    // Keep raw values, caches and raw DisplayText properties unchanged on the source model.
    internal bool TryGetFormattedNumber(out string text, out string? color, CultureInfo? culture = null) {
        if (Value is DateTime moment) culture = OfficeDateText.CultureFor(moment, culture);
        text = CultureText(culture) ?? (Kind == IWorkCellKind.Formula && Value != null ? CachedDisplayText : DisplayText);
        color = null;
        if (NumberFormat == null || !CachedValueIsComplete || HasDecodeError || RichText is { Paragraphs.Count: > 0 }) return false;
        string code = NumberFormat.ToSpreadsheetFormatCode();
        if (NumberFormat.DateTimeFormat != null) {
            if (ValueKind != IWorkCellKind.DateTime || Value is not DateTime date) return false;
            string? display = SpreadsheetNumberFormatDisplay.FormatDateTimeValue(date, code, provider: culture);
            if (display == null) return false;
            text = display;
            return true;
        }
        if (Value is not double number) return false;
        if (NumberFormat.Kind == IWorkNumberFormatKind.Duration) {
            if (ValueKind != IWorkCellKind.Duration) return false;
            if (NumberFormat.DurationFormat!.LargestUnit == IWorkDurationUnit.Day) {
                string? days = SpreadsheetNumberFormatDisplay.FormatNumericValue(number / 86400d, code, culture);
                if (days == null) return false;
                text = days;
                return true;
            }
            if (!SpreadsheetNumberFormatDisplay.TryFormatElapsedValue(number / 86400d, code, out string duration, culture)) return false;
            text = duration;
            return true;
        }
        if (ValueKind != IWorkCellKind.Number) return false;
        string? formatted = SpreadsheetNumberFormatDisplay.FormatNumericValue(number, code, culture);
        if (formatted == null) return false;
        text = formatted;
        color = SpreadsheetNumberFormatDisplay.GetNumericFormatColor(number, code);
        return true;
    }

    // The number, date or duration of a cell without a number format, or null when the invariant display text applies.
    private string? CultureText(CultureInfo? culture) => culture == null || Value == null ? null : ValueKind switch {
        IWorkCellKind.Number => OfficeRoundTripNumberText.FormatObject(Value, culture),
        IWorkCellKind.DateTime when Value is DateTime date => date.ToString("G", culture),
        IWorkCellKind.Duration when Value is double seconds => OfficeRoundTripNumberText.FormatObject(seconds, culture) + "s",
        _ => null
    };
}
