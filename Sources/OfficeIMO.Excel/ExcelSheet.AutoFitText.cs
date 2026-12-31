using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using System.Globalization;
using System.Text;
using OfficeIMO.Spreadsheet;
using XCellValues = OfficeIMO.Excel.ExcelCellValueType;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // The deterministic font estimates need the same allowance in both directions:
        // a row must wrap at the width that column autofit reserves for its text.
        private const double AutoFitTextWidthSafetyFactor = 1.22D;

        /// <summary>Resolves display inheritance without changing the cell or treating an explicit XF zero as absent.</summary>
        private static uint ResolveDisplayStyleIndex(uint? explicitStyle, ExcelGridRow? row, int column) {
            if (explicitStyle.HasValue) return explicitStyle.Value;
            if (row?.Grid is not ExcelWorksheetGrid sheetData) return 0U;
            return ResolveInheritedCellStyle(sheetData, row, column);
        }

        private static uint GetCellDisplayStyleIndex(ExcelGridCell cell) {
            if (cell.StyleIndex is uint style) return style;
            string? reference = cell.Reference;
            return string.IsNullOrEmpty(reference) ? 0U
                : ResolveDisplayStyleIndex(null, cell.Row as ExcelGridRow, GetColumnIndex(reference!));
        }

        private static bool IsSimpleAutoFitCharacter(char value)
            => (value >= '0' && value <= '9')
            || value == '.'
            || value == ','
            || value == '-'
            || value == '+'
            || value == '/'
            || value == ':'
            || value == ' '
            || value == '%';

        /// <summary>
        /// Adds the shared-string part AutoFit has always initialized on first use. Adding a part is a write, so scans that
        /// hold the read lock call this before taking it.
        /// </summary>
        private void EnsureAutoFitSharedStringPart() {
            Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                if (ExcelPartRef.Workbook(_excelDocument).WorkbookSharedStrings.IsNone) _ = _excelDocument.SharedStringCount;
            });
        }

        private AutoFitTextContext CreateAutoFitTextContext(bool includeSharedStrings = true) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            var styles = AutoFitStyleCatalog.Read(ExcelDocument.ReadWorkbookStyles(workbook));
            if (!includeSharedStrings) return new AutoFitTextContext(styles);

            ExcelPartRef strings = workbook.WorkbookSharedStrings;
            if (strings.IsNone) {
                // AutoFit has always initialized the shared-string part on first use.
                _ = _excelDocument.SharedStringCount;
                strings = workbook.WorkbookSharedStrings;
            }
            return new AutoFitTextContext(styles, strings.Root.Children(OfficeXmlNamespaces.SpreadsheetML, "si").ToList());
        }

        private string GetCellAutoFitText(ExcelGridCell cell, AutoFitTextContext? context = null) =>
            GetCellAutoFitText(cell, context ?? CreateAutoFitTextContext(cell.ValueType == XCellValues.SharedString), _excelDocument.DateSystem);

        private static string GetCellAutoFitText(ExcelGridCell cell, AutoFitTextContext context, ExcelDateSystem dateSystem) {
            var dataType = cell.ValueType;

            if (dataType == XCellValues.SharedString) {
                return FormatAutoFitTextValue(cell, GetCachedSharedStringText(cell, context), context);
            }

            uint styleIndex = GetCellDisplayStyleIndex(cell);
            if (dataType == XCellValues.InlineString) {
                return FormatAutoFitTextValue(ReadInlineCellText(cell.InlineString), styleIndex, context);
            }

            return GetAutoFitText(dataType, styleIndex, cell.ValueText ?? string.Empty, context, dateSystem);
        }

        private string GetCompactAutoFitText(ExcelStoredCell cell, uint styleIndex, AutoFitTextContext context) {
            if (cell.ValueType == XCellValues.SharedString) {
                return int.TryParse(cell.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int id)
                    ? FormatAutoFitTextValue(GetCachedSharedStringText(id, context), styleIndex, context) : string.Empty;
            }
            return GetAutoFitText(cell.ValueType, styleIndex, cell.Value ?? string.Empty, context, _excelDocument.DateSystem);
        }

        /// <summary>The display text of a cell value that is not a shared string, from the cell's parts.</summary>
        private static string GetAutoFitText(ExcelCellValueType? dataType, uint styleIndex, string raw, AutoFitTextContext context, ExcelDateSystem dateSystem) {
            // A text format such as "Reference "@ shows its own text for empty inline text too.
            if (string.IsNullOrEmpty(raw) && dataType != ExcelCellValueType.InlineString) {
                return string.Empty;
            }

            if (dataType == ExcelCellValueType.Boolean) {
                return raw == "1" ? "TRUE" : raw == "0" ? "FALSE" : raw;
            }

            if (dataType == ExcelCellValueType.Error) {
                return raw;
            }

            if (dataType == ExcelCellValueType.Date
                && ExcelIsoDateText.TryParseForDisplay(raw, dateSystem, out DateTime date, out double serial)) {
                uint numberFormatId = GetCellNumberFormatId(styleIndex, context);
                string? formatCode = GetNumberFormatCode(numberFormatId, context);
                if (!string.IsNullOrWhiteSpace(formatCode) && !string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase)) {
                    return ExcelNumberFormatDisplay.FormatDateTimeText(date, numberFormatId, formatCode!, serial, dateSystem) ?? raw;
                }
            }

            if (dataType == null || dataType == ExcelCellValueType.Number) {
                return FormatAutoFitNumericText(styleIndex, raw, context, dateSystem);
            }

            return dataType is ExcelCellValueType.String or ExcelCellValueType.InlineString ? FormatAutoFitTextValue(Utilities.ExcelSanitizer.DecodeXString(raw), styleIndex, context) : raw;
        }

        private static string FormatAutoFitTextValue(ExcelGridCell cell, string text, AutoFitTextContext context) =>
            FormatAutoFitTextValue(text, GetCellDisplayStyleIndex(cell), context);

        private static string FormatAutoFitTextValue(string text, uint styleIndex, AutoFitTextContext context) =>
            SpreadsheetNumberFormatDisplay.FormatTextValue(text, GetNumberFormatCode(GetCellNumberFormatId(styleIndex, context), context));

        private static string FormatAutoFitNumericText(uint styleIndex, string raw, AutoFitTextContext context, ExcelDateSystem dateSystem) {
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)) {
                return raw;
            }

            uint numberFormatId = GetCellNumberFormatId(styleIndex, context);
            if (numberFormatId == 0U) {
                return raw;
            }

            string? formatCode = GetNumberFormatCode(numberFormatId, context);

            return ExcelNumberFormatDisplay.FormatNumericText(value, numberFormatId, formatCode, raw, dateSystem);
        }

        private static uint GetCellNumberFormatId(ExcelGridCell cell, AutoFitTextContext context) {
            return GetCellNumberFormatId(GetCellDisplayStyleIndex(cell), context);
        }

        private static uint GetCellNumberFormatId(uint styleIndex, AutoFitTextContext context) {
            if (context.NumberFormatIdsByStyle.TryGetValue(styleIndex, out uint cachedFormatId)) {
                return cachedFormatId;
            }

            uint numberFormatId = context.Styles.GetNumberFormatId(styleIndex);
            context.NumberFormatIdsByStyle[styleIndex] = numberFormatId;

            return numberFormatId;
        }

        private static string? GetNumberFormatCode(uint numberFormatId, AutoFitTextContext context) {
            if (context.NumberFormatCodes.TryGetValue(numberFormatId, out string? cachedCode)) {
                return cachedCode;
            }

            string? code = GetNumberFormatCodeCore(numberFormatId, context);
            context.NumberFormatCodes[numberFormatId] = code;

            return code;
        }

        private static string? GetNumberFormatCodeCore(uint numberFormatId, AutoFitTextContext context) {
            string? builtIn = ExcelBuiltInNumberFormats.GetCode(numberFormatId);
            if (builtIn != null) {
                return builtIn;
            }

            return context.Styles.GetCustomNumberFormat(numberFormatId);
        }

        private static bool TryGetSharedStringIndex(ExcelGridCell cell, out int id) {
            var raw = cell.ValueText;
            return int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out id);
        }

        private static string GetCachedSharedStringText(ExcelGridCell cell, AutoFitTextContext context) =>
            TryGetSharedStringIndex(cell, out int id) ? GetCachedSharedStringText(id, context) : string.Empty;

        private static string GetCachedSharedStringText(int id, AutoFitTextContext context) {
            if (context.SharedStringTexts.TryGetValue(id, out string? cachedText)) {
                return cachedText;
            }

            var sharedStrings = context.SharedStrings;
            string text = sharedStrings != null && id >= 0 && id < sharedStrings.Count
                ? GetSharedStringText(sharedStrings[id])
                : string.Empty;

            context.SharedStringTexts[id] = text;

            return text;
        }

        private static IReadOnlyList<AutoFitTextRun>? GetCellAutoFitRichTextRuns(ExcelWorksheetScan.CellValueView cell,
            uint styleIndex, int? sharedId, AutoFitTextContext context) {
            if (sharedId is int id) return GetSharedStringAutoFitRichTextRuns(id, styleIndex, context);
            if (cell.ValueType != XCellValues.InlineString || cell.InlineString.IsNone) return null;
            return FormatAutoFitRichTextRuns(GetInlineStringRichTextRuns(cell.InlineString), styleIndex, context);
        }

        /// <summary>The runs of a shared string as a cell in <paramref name="styleIndex"/> shows them; null for plain text.</summary>
        private static IReadOnlyList<AutoFitTextRun>? GetSharedStringAutoFitRichTextRuns(int id, uint styleIndex, AutoFitTextContext context) {
            if (!context.SharedStringRichTextRuns.TryGetValue(id, out IReadOnlyList<AutoFitTextRun>? runs)) {
                var sharedStrings = context.SharedStrings;
                runs = sharedStrings != null && id >= 0 && id < sharedStrings.Count
                    ? GetSharedStringRichTextRuns(sharedStrings[id]) : null;
                context.SharedStringRichTextRuns[id] = runs;
            }
            return FormatAutoFitRichTextRuns(runs, styleIndex, context);
        }

        private static IReadOnlyList<AutoFitTextRun>? FormatAutoFitRichTextRuns(IReadOnlyList<AutoFitTextRun>? runs, uint styleIndex, AutoFitTextContext context) {
            if (runs == null || runs.Count == 0) return runs;
            string? formatCode = GetNumberFormatCode(GetCellNumberFormatId(styleIndex, context), context);
            if (string.IsNullOrEmpty(formatCode) || string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase)
                || string.Equals(formatCode, "@", StringComparison.Ordinal)) return runs;
            string raw = string.Concat(runs.Select(run => run.Text));
            var displayedRuns = new List<AutoFitTextRun>();
            SpreadsheetNumberFormatDisplay.ComposeTextValue(raw, formatCode, (text, isValue) => {
                if (isValue) displayedRuns.AddRange(runs);
                else if (text.Length > 0) displayedRuns.Add(new AutoFitTextRun(text, null, null, null, null, null));
            });
            return displayedRuns;
        }

        private sealed class AutoFitTextContext {
            internal AutoFitTextContext(AutoFitStyleCatalog styles, IReadOnlyList<OfficeXmlNode>? sharedStrings = null) {
                Styles = styles;
                SharedStrings = sharedStrings;
            }

            internal AutoFitStyleCatalog Styles { get; }
            internal IReadOnlyList<OfficeXmlNode>? SharedStrings { get; }
            internal Dictionary<uint, uint> NumberFormatIdsByStyle { get; } = new Dictionary<uint, uint>();
            internal Dictionary<uint, string?> NumberFormatCodes { get; } = new Dictionary<uint, string?>();
            /// <summary>Date width samples by number format and value sign (0 positive, 1 negative, 2 zero); null when the format shows no date.</summary>
            internal Dictionary<(uint NumberFormatId, int Sign), string?> DateSamples { get; } = new Dictionary<(uint NumberFormatId, int Sign), string?>();
            internal Dictionary<int, string> SharedStringTexts { get; } = new Dictionary<int, string>();
            internal Dictionary<int, IReadOnlyList<AutoFitTextRun>?> SharedStringRichTextRuns { get; } = new Dictionary<int, IReadOnlyList<AutoFitTextRun>?>();
        }

        private static IReadOnlyList<AutoFitTextRun>? GetSharedStringRichTextRuns(OfficeXmlNode item) =>
            GetInlineStringRichTextRuns(item, underlineNoneIsExplicit: false) ??
            (item.Child(OfficeXmlNamespaces.SpreadsheetML, "r").Exists &&
                item.Child(OfficeXmlNamespaces.SpreadsheetML, "t").IsNone ? Array.Empty<AutoFitTextRun>() : null);

        private static IReadOnlyList<AutoFitTextRun>? GetInlineStringRichTextRuns(OfficeXmlNode inlineString,
            bool underlineNoneIsExplicit = true) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            if (inlineString.IsNone || inlineString.Child(spreadsheet, "t").Exists) return null;
            List<AutoFitTextRun>? runs = null;
            foreach (OfficeXmlNode run in inlineString.Children(spreadsheet, "r")) {
                string text = Utilities.ExcelSanitizer.DecodeXString(run.Child(spreadsheet, "t").InnerText);
                if (text.Length == 0) continue;
                OfficeXmlNode properties = run.Child(spreadsheet, "rPr");
                OfficeXmlNode underline = properties.Child(spreadsheet, "u");
                var value = new AutoFitTextRun(text,
                    properties.Child(spreadsheet, "rFont").Attribute("val"),
                    properties.Child(spreadsheet, "sz").DoubleAttribute("val"),
                    ReadInlineRunFlag(properties.Child(spreadsheet, "b")),
                    ReadInlineRunFlag(properties.Child(spreadsheet, "i")),
                    underline.Exists ? !underlineNoneIsExplicit || underline.Attribute("val") != "none" : null);
                (runs ??= new List<AutoFitTextRun>()).Add(value);
            }
            return runs;
        }

        private static bool? ReadInlineRunFlag(OfficeXmlNode property) =>
            property.Exists ? property.BooleanAttribute("val") ?? true : null;

        private static string GetSharedStringText(OfficeXmlNode item) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode plain = item.Child(spreadsheet, "t");
            if (plain.Exists) return Utilities.ExcelSanitizer.DecodeXString(plain.InnerText);

            var text = new StringBuilder();
            foreach (OfficeXmlNode runText in item.ContentDescendants(spreadsheet, "t")) {
                text.Append(Utilities.ExcelSanitizer.DecodeXString(runText.InnerText));
            }
            return text.ToString();
        }

        internal readonly struct AutoFitTextRun {
            internal AutoFitTextRun(string text, string? familyName, double? size, bool? bold, bool? italic, bool? underline) {
                Text = text;
                FamilyName = familyName;
                Size = size;
                Bold = bold;
                Italic = italic;
                Underline = underline;
            }

            internal string Text { get; }
            private string? FamilyName { get; }
            private double? Size { get; }
            private bool? Bold { get; }
            private bool? Italic { get; }
            private bool? Underline { get; }

            internal string Signature => string.Join("\u001f", new[] {
                Text,
                FamilyName ?? string.Empty,
                Size.HasValue ? InvariantNumberText.Get(Size.Value) : string.Empty,
                Bold?.ToString() ?? string.Empty,
                Italic?.ToString() ?? string.Empty,
                Underline?.ToString() ?? string.Empty
            });

            internal OfficeFontInfo CreateFontInfo(OfficeFontInfo fallback) {
                var style = fallback.Style;
                style = ApplyStyle(style, OfficeFontStyle.Bold, Bold);
                style = ApplyStyle(style, OfficeFontStyle.Italic, Italic);
                style = ApplyStyle(style, OfficeFontStyle.Underline, Underline);

                return new OfficeFontInfo(
                    string.IsNullOrWhiteSpace(FamilyName) ? fallback.FamilyName : FamilyName,
                    Size.HasValue && Size.Value > 0 ? Size.Value : fallback.Size,
                    style);
            }

            private static OfficeFontStyle ApplyStyle(OfficeFontStyle style, OfficeFontStyle flag, bool? value) {
                if (!value.HasValue) {
                    return style;
                }

                return value.Value ? style | flag : style & ~flag;
            }

        }
    }
}
