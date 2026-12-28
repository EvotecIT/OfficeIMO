using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Worksheet page physical margins.
    /// </summary>
    public sealed class ExcelSheetPageMargins {
        internal ExcelSheetPageMargins() { }

        /// <summary>Left physical margin.</summary>
        public OfficeLength Left { get; internal set; }
        /// <summary>Right physical margin.</summary>
        public OfficeLength Right { get; internal set; }
        /// <summary>Top physical margin.</summary>
        public OfficeLength Top { get; internal set; }
        /// <summary>Bottom physical margin.</summary>
        public OfficeLength Bottom { get; internal set; }
        /// <summary>Distance from the top of the page to the header.</summary>
        public OfficeLength HeaderDistance { get; internal set; }
        /// <summary>Distance from the bottom of the page to the footer.</summary>
        public OfficeLength FooterDistance { get; internal set; }
    }

    /// <summary>
    /// Worksheet print options that are stored in the Open XML printOptions element.
    /// </summary>
    internal sealed class ExcelSheetPrintOptions {
        /// <summary>Gets whether worksheet gridlines are printed, when configured.</summary>
        public bool? PrintGridLines { get; internal set; }

        /// <summary>Gets whether row and column headings are printed, when configured.</summary>
        public bool? PrintHeadings { get; internal set; }

        /// <summary>Gets whether the sheet is centered horizontally when printed, when configured.</summary>
        public bool? HorizontalCentered { get; internal set; }

        /// <summary>Gets whether the sheet is centered vertically when printed, when configured.</summary>
        public bool? VerticalCentered { get; internal set; }
    }

    /// <summary>
    /// Worksheet print title rows and columns.
    /// </summary>
    public sealed class ExcelPrintTitles {
        internal ExcelPrintTitles() { }

        /// <summary>First repeated row, one-based.</summary>
        public int? FirstRow { get; internal set; }
        /// <summary>Last repeated row, one-based.</summary>
        public int? LastRow { get; internal set; }
        /// <summary>First repeated column, one-based.</summary>
        public int? FirstColumn { get; internal set; }
        /// <summary>Last repeated column, one-based.</summary>
        public int? LastColumn { get; internal set; }
        /// <summary>Whether repeated rows are configured.</summary>
        public bool HasRows => FirstRow.HasValue && LastRow.HasValue;
        /// <summary>Whether repeated columns are configured.</summary>
        public bool HasColumns => FirstColumn.HasValue && LastColumn.HasValue;
    }

    public partial class ExcelSheet {
        /// <summary>
        /// Reads worksheet print options.
        /// </summary>
        internal ExcelSheetPrintOptions ReadPrintOptions() =>
            ReadWorksheetObject(worksheet => {
                OfficeXmlNode options = worksheet.Child(WorksheetMarkup, "printOptions");
                return new ExcelSheetPrintOptions {
                    PrintGridLines = options.BooleanAttribute("gridLines"),
                    PrintHeadings = options.BooleanAttribute("headings"),
                    HorizontalCentered = options.BooleanAttribute("horizontalCentered"),
                    VerticalCentered = options.BooleanAttribute("verticalCentered")
                };
            }, readsCells: false);

        /// <summary>
        /// Sets worksheet print options. Null values leave the current option unchanged.
        /// </summary>
        internal void SetPrintOptionsCore(
            bool? printGridLines = null,
            bool? printHeadings = null,
            bool? horizontalCentered = null,
            bool? verticalCentered = null,
            bool save = true) {
            if (!printGridLines.HasValue
                && !printHeadings.HasValue
                && !horizontalCentered.HasValue
                && !verticalCentered.HasValue) {
                return;
            }

            EditWorksheetObject(worksheet => {
                OfficeXmlNode options = AddWorksheetObject(worksheet, "printOptions", "pageMargins", "pageSetup",
                    "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors",
                    "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "picture", "oleObjects", "controls",
                    "webPublishItems", "tableParts");
                if (printGridLines.HasValue) {
                    options.SetBooleanAttribute("gridLines", printGridLines);
                    options.SetBooleanAttribute("gridLinesSet", true);
                }
                if (printHeadings.HasValue) options.SetBooleanAttribute("headings", printHeadings);
                if (horizontalCentered.HasValue) options.SetBooleanAttribute("horizontalCentered", horizontalCentered);
                if (verticalCentered.HasValue) options.SetBooleanAttribute("verticalCentered", verticalCentered);
                return true;
            }, save);
        }

        /// <summary>
        /// Gets the worksheet print area range, or null when no print area is configured.
        /// </summary>
        internal string? GetPrintAreaText() {
            return _excelDocument.GetNamedRangeText("_xlnm.Print_Area", this);
        }

        /// <summary>
        /// Gets worksheet print title rows and columns.
        /// </summary>
        internal ExcelPrintTitles ReadPrintTitles() {
            var titles = new ExcelPrintTitles();
            string? definedName = _excelDocument.GetNamedRangeText("_xlnm.Print_Titles", this);
            if (string.IsNullOrWhiteSpace(definedName)) {
                return titles;
            }

            foreach (string part in SplitDefinedNameParts(definedName!)) {
                string reference = StripSheetPrefix(part).Replace("$", string.Empty);
                int separator = reference.IndexOf(':');
                if (separator <= 0 || separator >= reference.Length - 1) {
                    continue;
                }

                string start = reference.Substring(0, separator);
                string end = reference.Substring(separator + 1);
                if (int.TryParse(start, out int firstRow) &&
                    int.TryParse(end, out int lastRow) &&
                    firstRow > 0 &&
                    lastRow >= firstRow) {
                    titles.FirstRow = firstRow;
                    titles.LastRow = lastRow;
                    continue;
                }

                int firstColumn = ExcelA1.ColumnLettersToIndex(start);
                int lastColumn = ExcelA1.ColumnLettersToIndex(end);
                if (firstColumn > 0 && lastColumn >= firstColumn) {
                    titles.FirstColumn = firstColumn;
                    titles.LastColumn = lastColumn;
                }
            }

            return titles;
        }

        /// <summary>True for two or more ranges separated by commas. A formula can hold commas too, in a call or a text.</summary>
        internal static bool TryReadSeveralRanges(string text, out string[] ranges) {
            ranges = SplitDefinedNameParts(text).ToArray();
            return ranges.Length > 1 && ranges.All(static range => ExcelReference.TryParse(range, out _));
        }

        internal static IEnumerable<string> SplitDefinedNameParts(string text, bool keepEmpty = false) {
            var parts = new List<string>();
            int start = 0;
            bool inQuote = false;
            for (int i = 0; i < text.Length; i++) {
                char ch = text[i];
                if (ch == '\'') {
                    if (inQuote && i + 1 < text.Length && text[i + 1] == '\'') {
                        i++;
                    } else {
                        inQuote = !inQuote;
                    }
                } else if (ch == ',' && !inQuote) {
                    AddPart(text, start, i - start, parts, keepEmpty);
                    start = i + 1;
                }
            }

            AddPart(text, start, text.Length - start, parts, keepEmpty);
            return parts;
        }

        private static List<string> SplitDefinedNameParts(string text, int maximumParts, out bool exceeded) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumParts);

            var parts = new List<string>(Math.Min(maximumParts, 16));
            int start = 0;
            bool inQuote = false;
            for (int i = 0; i < text.Length; i++) {
                char ch = text[i];
                if (ch == '\'') {
                    if (inQuote && i + 1 < text.Length && text[i + 1] == '\'') {
                        i++;
                    } else {
                        inQuote = !inQuote;
                    }
                } else if (ch == ',' && !inQuote) {
                    if (!TryAddBoundedDefinedNamePart(text, start, i - start, maximumParts, parts)) {
                        exceeded = true;
                        return parts;
                    }

                    start = i + 1;
                }
            }

            exceeded = !TryAddBoundedDefinedNamePart(text, start, text.Length - start, maximumParts, parts);
            return parts;
        }

        private static bool TryAddBoundedDefinedNamePart(string text, int start, int length, int maximumParts, List<string> parts) {
            int end = start + length;
            while (start < end && char.IsWhiteSpace(text[start])) {
                start++;
            }

            while (end > start && char.IsWhiteSpace(text[end - 1])) {
                end--;
            }

            if (start >= end) {
                return true;
            }

            if (parts.Count >= maximumParts) {
                return false;
            }

            parts.Add(text.Substring(start, end - start));
            return true;
        }

        private static void AddPart(string text, int start, int length, List<string> parts, bool keepEmpty) {
            string part = text.Substring(start, length).Trim();
            if (keepEmpty || part.Length > 0) {
                parts.Add(part);
            }
        }

        private static string StripSheetPrefix(string reference) {
            int separator = reference.LastIndexOf('!');
            return separator >= 0 ? reference.Substring(separator + 1) : reference;
        }
    }
}
