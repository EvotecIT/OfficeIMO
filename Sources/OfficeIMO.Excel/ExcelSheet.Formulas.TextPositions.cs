using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool UseUnicodeFormulaTextPositions() {
            if (_formulaCalculationContext is { IsDisposed: false } context)
                return context.UsesUnicodeTextPositions ??= _excelDocument.ReadUnicodeFormulaTextPositionMode();
            return _excelDocument.ReadUnicodeFormulaTextPositionMode();
        }

        private static int CountFormulaTextPositions(string text, int limit, bool unicode) {
            if (!unicode) return limit;
            int count = 0;
            for (int index = 0; index < limit; count++) index = NextFormulaTextPosition(text, index);
            return count;
        }

        private static int OffsetFormulaTextPosition(string text, int index, int count, bool unicode) {
            if (!unicode) return index + Math.Min(count, text.Length - index);
            while (count > 0 && index < text.Length) {
                count--;
                index = NextFormulaTextPosition(text, index);
            }
            return index;
        }

        private static int NextFormulaTextPosition(string text, int index) =>
            index + (index + 1 < text.Length && char.IsSurrogatePair(text, index) ? 2 : 1);

        private bool TryEvaluateReplaceText(IReadOnlyList<string> tokens, out FormulaArgumentValue result) {
            result = default;
            if (tokens.Count != 4
                || !TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue source) || source.IsUnresolvedFormula
                || !TryResolveReplaceSelectors(tokens, out FormulaArgumentValue start, out FormulaArgumentValue length,
                    out FormulaArgumentValue replacement)) return false;
            result = ReplaceFormulaText(source, start, length, replacement, UseUnicodeFormulaTextPositions());
            return true;
        }

        private bool TryEvaluateArrayReplaceText(string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            var tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 4
                || !TryEvaluateArrayValue(tokens[0], depth + 1, out FormulaArrayValue source, preserveScalarValue: true)
                || !TryResolveReplaceSelectors(tokens, out FormulaArgumentValue start, out FormulaArgumentValue length,
                    out FormulaArgumentValue replacement)) return false;

            bool unicode = UseUnicodeFormulaTextPositions();
            var results = new FormulaArgumentValue[source.Values.Length];
            int remainingText = CoerceValueHelper.SharedStringCharacterLimit * 32;
            for (int index = 0; index < results.Length; index++) {
                FormulaArgumentValue value = ReplaceFormulaText(source.Values[index], start, length, replacement, unicode);
                if (!value.IsError && value.Text is string text) {
                    if (text.Length > remainingText) return false;
                    remainingText -= text.Length;
                }
                results[index] = value;
            }
            array = new FormulaArrayValue(source.Rows, source.Columns, results, isScalarArgument: source.IsScalarArgument);
            return true;
        }

        private bool TryResolveReplaceSelectors(IReadOnlyList<string> tokens,
            out FormulaArgumentValue start, out FormulaArgumentValue length, out FormulaArgumentValue replacement) {
            length = replacement = default;
            return TryResolveFormulaArgument(tokens[1], out start) && !start.IsUnresolvedFormula
                && TryResolveFormulaArgument(tokens[2], out length) && !length.IsUnresolvedFormula
                && TryResolveFormulaArgument(tokens[3], out replacement) && !replacement.IsUnresolvedFormula;
        }

        private static FormulaArgumentValue ReplaceFormulaText(FormulaArgumentValue source, FormulaArgumentValue start,
            FormulaArgumentValue length, FormulaArgumentValue replacement, bool unicode) {
            if (source.IsError) return source;
            if (start.IsError) return start;
            if (!TryResolveReplacePosition(start, out int first) || first < 1) return FormulaArgumentValue.Error("#VALUE!");
            if (length.IsError) return length;
            if (!TryResolveReplacePosition(length, out int count) || count < 0) return FormulaArgumentValue.Error("#VALUE!");
            if (replacement.IsError) return replacement;

            string text = FormulaValueToText(source);
            int left = OffsetFormulaTextPosition(text, 0, first - 1, unicode);
            int right = OffsetFormulaTextPosition(text, left, count, unicode);
            string inserted = FormulaValueToText(replacement);
            return (long)text.Length - (right - left) + inserted.Length > CoerceValueHelper.SharedStringCharacterLimit
                ? FormulaArgumentValue.Error("#VALUE!")
                : FormulaArgumentValue.FromExcelTextSlice(text.Substring(0, left) + inserted + text.Substring(right), !unicode);
        }

        private static bool TryResolveReplacePosition(FormulaArgumentValue value, out int position) {
            position = 0;
            double numeric = value.Number ?? 0;
            if ((value.HasValue && !value.Number.HasValue
                && !OfficeRoundTripText.TryParse(value.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out numeric))
                || !IsFinite(numeric)) return false;
            numeric = Math.Truncate(numeric);
            if (numeric >= int.MaxValue) return false;
            position = numeric < 0 ? -1 : (int)numeric;
            return true;
        }

    }

    public partial class ExcelDocument {
        internal bool ReadUnicodeFormulaTextPositionMode() => ReadWorkbookMarkup(static workbook => {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            const string compatibilityNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion";
            const string compatibilityExtension = "{D14903EA-33C4-47F7-8F05-3474C54BE107}";
            var extensions = workbook.Child(spreadsheet, "extLst");
            foreach (var extension in extensions.Children(spreadsheet, "ext")) {
                if (!string.Equals(extension.Attribute("uri"), compatibilityExtension, StringComparison.OrdinalIgnoreCase)) continue;
                foreach (var version in extension.Children()) {
                    if (version.NamespaceUri == compatibilityNamespace && version.LocalName == "version")
                        return version.UInt32Attribute("setVersion") is uint number && number >= 2U;
                }
            }
            return false;
        });
    }
}
