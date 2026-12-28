using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    /// <summary>Writes the parts of a date or time format in their order, with the language it names. Returns false, and changes nothing, when ODF has no counterpart for a part.</summary>
    private static bool WriteDateTimeParts(OdsDataStyle target, SpreadsheetNumberFormatSyntax format) {
        if (!format.IsValid) return false;
        IReadOnlyList<SpreadsheetNumberFormatToken> tokens = format.Tokens;
        int end = tokens.TakeWhile(static token => token.Kind != SpreadsheetNumberFormatTokenKind.SectionSeparator).Count();
        // Excel ends many date formats with a section that shows text as it is.
        if (end + 1 == tokens.Count || tokens.Skip(end + 1).Any(static token => token.Kind != SpreadsheetNumberFormatTokenKind.TextPlaceholder)) return false;
        var parts = new List<XElement>();
        var words = new StringBuilder();
        CultureInfo? culture = null;
        bool elapsed = false;
        XElement Part(string name, bool isLong, params XAttribute[] attributes) {
            FlushWords();
            var part = new XElement(OdfNamespaces.Number + name, isLong ? new XAttribute(OdfNamespaces.Number + "style", "long") : null, attributes);
            parts.Add(part);
            return part;
        }
        void FlushWords() {
            if (words.Length == 0) return;
            parts.Add(new XElement(OdfNamespaces.Number + "text", words.ToString()));
            words.Clear();
        }
        for (int index = 0; index < end; index++) {
            SpreadsheetNumberFormatToken token = tokens[index];
            if (SpreadsheetNumberFormatDisplay.TryReadMeridiem(format, index, out string meridiem, out int lastIndex)) {
                if (meridiem.Length != "AM/PM".Length) return false;
                Part("am-pm", false);
                index = lastIndex;
            } else if (SpreadsheetNumberFormatDisplay.ElapsedUnit(token) is var unit && unit != '\0') {
                // ODF counts the largest unit of a time in full, so an elapsed unit has to come first.
                if (target.Kind != OdsDataStyleKind.Time || parts.Any(static part => part.Name != OdfNamespaces.Number + "text")) return false;
                elapsed = true;
                Part(unit == 'h' ? "hours" : unit == 'm' ? "minutes" : "seconds", token.Value.Length > 1);
            } else if (token.Kind == SpreadsheetNumberFormatTokenKind.DateTimeSymbol) {
                int length = token.Text.Length;
                switch (char.ToLowerInvariant(token.Text[0])) {
                    case 'y': Part("year", length > 2); break;
                    case 'd': Part(length > 2 ? "day-of-week" : "day", length is 2 or > 3); break;
                    case 'h': Part("hours", length > 1); break;
                    case 's': Part("seconds", length > 1); break;
                    case 'm' when length <= 2 && SpreadsheetNumberFormatDisplay.IsTemporalMinute(tokens, index): Part("minutes", length > 1); break;
                    case 'm' when length <= 4:
                        if (length > 2) Part("month", length > 3, new XAttribute(OdfNamespaces.Number + "textual", "true"));
                        else Part("month", length > 1);
                        break;
                    default: return false;
                }
            } else if (SpreadsheetNumberFormatDisplay.IsFractionalSecond(tokens, index)) {
                parts[parts.Count - 1].SetAttributeValue(OdfNamespaces.Number + "decimal-places", token.Text.Length);
            } else if (SpreadsheetNumberFormatDisplay.IsFractionalSecond(tokens, index + 1)) {
                // The decimal separator belongs to the seconds.
            } else if (token.Kind == SpreadsheetNumberFormatTokenKind.Currency && token.Value.Length == 0) {
                if (!string.IsNullOrEmpty(token.LocaleCode) && !TryReadFormatCulture(token.LocaleCode!, ref culture)) return false;
            } else if (token.Kind == SpreadsheetNumberFormatTokenKind.Literal) {
                if (token.Text[0] == '*') return false;
                words.Append(token.Text[0] == '_' ? " " : token.Value);
            } else if (token.Kind is SpreadsheetNumberFormatTokenKind.GroupSeparator or SpreadsheetNumberFormatTokenKind.ScalingSeparator
                or SpreadsheetNumberFormatTokenKind.DecimalSeparator || token.Kind == SpreadsheetNumberFormatTokenKind.Other && !char.IsLetterOrDigit(token.Text[0])) {
                words.Append(token.Text);
            } else {
                return false;
            }
        }
        FlushWords();
        if (parts.All(static part => part.Name == OdfNamespaces.Number + "text")) return false;
        if (target.Kind == OdsDataStyleKind.Time && parts.Any(static part => part.Name.LocalName is "year" or "month" or "day" or "day-of-week")) return false;
        target.Element.ReplaceNodes(parts);
        if (elapsed) target.Element.SetAttributeValue(OdfNamespaces.Number + "truncate-on-overflow", "false");
        if (culture != null) {
            string[] tag = culture.Name.Split('-');
            target.Element.SetAttributeValue(OdfNamespaces.Number + "language", tag[0]);
            if (tag.Length > 2) target.Element.SetAttributeValue(OdfNamespaces.Number + "script", tag[1]);
            if (tag.Length > 1) target.Element.SetAttributeValue(OdfNamespaces.Number + "country", tag[tag.Length - 1]);
        }
        return true;
    }

    /// <summary>Reads the language of a format. The codes for the date and time of the system name none.</summary>
    private static bool TryReadFormatCulture(string code, ref CultureInfo? culture) {
        if (code.StartsWith("x-", StringComparison.OrdinalIgnoreCase) || code.Equals("F800", StringComparison.OrdinalIgnoreCase) || code.Equals("F400", StringComparison.OrdinalIgnoreCase)) return true;
        try {
            if (!int.TryParse(code, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int number)) {
                culture = CultureInfo.GetCultureInfo(code);
                return true;
            }
            // Other digits and calendars than the usual ones are chosen by the upper two bytes.
            if ((number >> 24 & 0xFF) > 1 || (number >> 16 & 0xFF) > 1) return false;
            if ((number & 0xFFFF) != 0) culture = CultureInfo.GetCultureInfo(number & 0xFFFF);
            return true;
        } catch (CultureNotFoundException) {
            return false;
        }
    }
}
