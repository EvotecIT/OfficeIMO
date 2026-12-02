using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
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

        private AutoFitTextContext CreateAutoFitTextContext(bool includeSharedStrings = true) {
            var styles = AutoFitStyleCatalog.Read(ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(_excelDocument)));
            return new AutoFitTextContext(styles,
                includeSharedStrings ? _excelDocument.SharedStringTablePart.SharedStringTable?.Elements<SharedStringItem>().ToList() : null);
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

        /// <summary>The display text of a cell value that is neither a shared nor an inline string, from the cell's parts.</summary>
        private static string GetAutoFitText(ExcelCellValueType? dataType, uint styleIndex, string raw, AutoFitTextContext context, ExcelDateSystem dateSystem) {
            if (string.IsNullOrEmpty(raw)) {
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
                    return ExcelNumberFormatDisplay.FormatDateTimeText(date, numberFormatId, formatCode!, serial) ?? raw;
                }
            }

            if (dataType == null || dataType == ExcelCellValueType.Number) {
                return FormatAutoFitNumericText(styleIndex, raw, context, dateSystem);
            }

            return dataType == ExcelCellValueType.String ? FormatAutoFitTextValue(Utilities.ExcelSanitizer.DecodeXString(raw), styleIndex, context) : raw;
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
            IReadOnlyList<AutoFitTextRun>? runs;
            if (sharedId is int id) {
                if (!context.SharedStringRichTextRuns.TryGetValue(id, out runs)) {
                    var sharedStrings = context.SharedStrings;
                    runs = sharedStrings != null && id >= 0 && id < sharedStrings.Count
                        ? GetSharedStringRichTextRuns(sharedStrings[id]) : null;
                    context.SharedStringRichTextRuns[id] = runs;
                }
            } else if (cell.ValueType == XCellValues.InlineString) {
                runs = GetInlineStringRichTextRuns(cell.InlineString);
            } else {
                return null;
            }
            if (runs == null || runs.Count == 0) return runs;
            string? formatCode = GetNumberFormatCode(GetCellNumberFormatId(styleIndex, context), context);
            if (string.IsNullOrEmpty(formatCode) || string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase)
                || string.Equals(formatCode, "@", StringComparison.Ordinal)) return runs;
            string raw = string.Concat(runs.Select(run => run.Text));
            var displayedRuns = new List<AutoFitTextRun>();
            SpreadsheetNumberFormatDisplay.ComposeTextValue(raw, formatCode, (text, isValue) => {
                if (isValue) displayedRuns.AddRange(runs);
                else if (text.Length > 0) displayedRuns.Add(AutoFitTextRun.Create(text, null));
            });
            return displayedRuns;
        }

        private sealed class AutoFitTextContext {
            internal AutoFitTextContext(AutoFitStyleCatalog styles, IReadOnlyList<SharedStringItem>? sharedStrings = null) {
                Styles = styles;
                SharedStrings = sharedStrings;
            }

            internal AutoFitStyleCatalog Styles { get; }
            internal IReadOnlyList<SharedStringItem>? SharedStrings { get; }
            internal Dictionary<uint, uint> NumberFormatIdsByStyle { get; } = new Dictionary<uint, uint>();
            internal Dictionary<uint, string?> NumberFormatCodes { get; } = new Dictionary<uint, string?>();
            /// <summary>Date width samples by number format and value sign (0 positive, 1 negative, 2 zero); null when the format shows no date.</summary>
            internal Dictionary<(uint NumberFormatId, int Sign), string?> DateSamples { get; } = new Dictionary<(uint NumberFormatId, int Sign), string?>();
            internal Dictionary<int, string> SharedStringTexts { get; } = new Dictionary<int, string>();
            internal Dictionary<int, IReadOnlyList<AutoFitTextRun>?> SharedStringRichTextRuns { get; } = new Dictionary<int, IReadOnlyList<AutoFitTextRun>?>();
        }

        private static IReadOnlyList<AutoFitTextRun>? GetSharedStringRichTextRuns(SharedStringItem item) {
            if (item.Text != null) {
                return null;
            }

            var runs = item.Elements<Run>().ToList();
            if (runs.Count == 0) {
                return null;
            }

            return CreateAutoFitTextRuns(runs);
        }

        private static IReadOnlyList<AutoFitTextRun>? GetInlineStringRichTextRuns(OfficeXmlNode inlineString) {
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
                    underline.Exists ? underline.Attribute("val") != "none" : null);
                (runs ??= new List<AutoFitTextRun>()).Add(value);
            }
            return runs;
        }

        private static bool? ReadInlineRunFlag(OfficeXmlNode property) =>
            property.Exists ? property.BooleanAttribute("val") ?? true : null;

        private static IReadOnlyList<AutoFitTextRun> CreateAutoFitTextRuns(IReadOnlyList<Run> runs) {
            var result = new List<AutoFitTextRun>(runs.Count);
            foreach (var run in runs) {
                string text = Utilities.ExcelSanitizer.DecodeXString(run.Text?.Text ?? string.Empty);
                if (text.Length == 0) {
                    continue;
                }

                result.Add(AutoFitTextRun.Create(text, run.RunProperties));
            }

            return result;
        }

        private static string GetSharedStringText(SharedStringItem item) {
            if (item.Text != null) {
                return Utilities.ExcelSanitizer.DecodeXString(item.Text.Text ?? string.Empty);
            }

            var sb = new StringBuilder();
            foreach (var text in item.Descendants<Text>()) {
                sb.Append(Utilities.ExcelSanitizer.DecodeXString(text.Text));
            }

            return sb.ToString();
        }

        private static string GetInlineStringText(InlineString? inlineString) {
            if (inlineString == null) {
                return string.Empty;
            }

            if (inlineString.Text != null) {
                return Utilities.ExcelSanitizer.DecodeXString(inlineString.Text.Text ?? string.Empty);
            }

            var sb = new StringBuilder();
            foreach (var run in inlineString.Elements<Run>()) {
                if (run.Text != null) {
                    sb.Append(Utilities.ExcelSanitizer.DecodeXString(run.Text.Text));
                }
            }

            return sb.ToString();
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

            internal static AutoFitTextRun Create(string text, RunProperties? properties) {
                if (properties == null) {
                    return new AutoFitTextRun(text, null, null, null, null, null);
                }

                string? familyName = properties.GetFirstChild<RunFont>()?.Val?.Value;
                double? size = properties.GetFirstChild<FontSize>()?.Val?.Value;
                bool? bold = GetOptionalBoolean(properties.GetFirstChild<Bold>());
                bool? italic = GetOptionalBoolean(properties.GetFirstChild<Italic>());
                bool? underline = GetOptionalBoolean(properties.GetFirstChild<Underline>());
                return new AutoFitTextRun(text, familyName, size, bold, italic, underline);
            }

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

            private static bool? GetOptionalBoolean(OpenXmlLeafElement? element) {
                if (element == null) {
                    return null;
                }

                if (element is BooleanPropertyType booleanProperty && booleanProperty.Val != null) {
                    return booleanProperty.Val.Value;
                }

                return true;
            }
        }
    }
}
