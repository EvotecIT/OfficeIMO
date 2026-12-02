using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // Kept in a nested class so the patterns initialize on their own, apart from the workbook's shared static state.
        private static class AccessibilityPatterns {
            // English plus the default sheet prefixes of the most common Excel display languages.
            internal static readonly Regex DefaultSheetName = new Regex(
                @"^(Sheet|Arkusz|Tabelle|Feuil|Hoja|Foglio|Planilha|Plan|Blad|Blatt|List|Munka|Sayfa|Ark|Лист|Аркуш|Taulukko|Φύλλο)\s?\d+$",
                RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

            internal static readonly Regex HyperlinkFormula = new Regex(
                "^\\s*=?\\s*HYPERLINK\\s*\\(\\s*\"((?:[^\"]|\"\")*)\"\\s*(?:,\\s*\"((?:[^\"]|\"\")*)\"\\s*)?\\)\\s*$",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        }

        /// <summary>
        /// Inspects the workbook against an accessibility policy: alternative text for pictures, charts and shapes,
        /// table header rows, merged cells, default sheet names, hidden sheets with content, hyperlink text, text contrast
        /// and blank rows or columns used for layout.
        /// </summary>
        /// <remarks>Locations use sheet-qualified A1 references such as <c>Data!B3</c>; <see cref="OfficeAccessibilityFinding.LocationIndex"/> is the zero-based sheet index.</remarks>
        public OfficeAccessibilityReport InspectAccessibility(ExcelAccessibilityOptions? options = null) {
            options ??= new ExcelAccessibilityOptions();
            var findings = new List<OfficeAccessibilityFinding>();
            foreach (ExcelAccessibilityHit hit in InspectAccessibilityHits(options)) findings.Add(hit.Finding);
            return new OfficeAccessibilityReport("Excel", options.Profile, findings);
        }

        /// <summary>
        /// Reports workbook accessibility and compliance issues such as missing alt text, hidden sheets, merged cells, and missing table headers.
        /// </summary>
        [Obsolete("Use InspectAccessibility, which returns the OfficeAccessibilityReport shared with Word and PowerPoint.")]
        public ExcelAccessibilityReport AnalyzeAccessibility() {
            var findings = new List<ExcelAccessibilityFinding>();
            foreach (ExcelAccessibilityHit hit in InspectAccessibilityHits(new ExcelAccessibilityOptions())) {
                OfficeAccessibilityFinding finding = hit.Finding;
                findings.Add(new ExcelAccessibilityFinding(LegacyAccessibilityCategory(finding.Code),
                    (ExcelFindingSeverity)(int)finding.Severity, finding.Message, hit.SheetName, hit.Address));
            }
            return new ExcelAccessibilityReport(findings);
        }

        private static string LegacyAccessibilityCategory(string code) => code switch {
            OfficeDiagnosticCodes.AccessibilityMissingAlternativeText => "ImageAltText",
            OfficeDiagnosticCodes.AccessibilityHiddenSheetContent => "HiddenData",
            OfficeDiagnosticCodes.AccessibilityMergedCells => "MergedCells",
            OfficeDiagnosticCodes.AccessibilityMissingTableHeader => "TableHeaders",
            _ => code
        };

        private List<ExcelAccessibilityHit> InspectAccessibilityHits(ExcelAccessibilityOptions options) {
            var hits = new List<ExcelAccessibilityHit>();
            if (options.RequireDocumentTitle && string.IsNullOrWhiteSpace(Properties.Title)) {
                hits.Add(new ExcelAccessibilityHit(new OfficeAccessibilityFinding(OfficeAccessibilitySeverity.Error,
                    OfficeDiagnosticCodes.AccessibilityMissingDocumentTitle, "The workbook does not define a title.", "Workbook"), null, null));
            }

            var context = new ExcelAccessibilityContext(ExcelPartRef.Workbook(this), options);
            IReadOnlyList<ExcelSheet> sheets = Sheets;
            for (int index = 0; index < sheets.Count; index++) {
                InspectSheetAccessibility(sheets[index], index, context, hits);
            }
            return hits;
        }

        private static void InspectSheetAccessibility(ExcelSheet sheet, int sheetIndex, ExcelAccessibilityContext context, List<ExcelAccessibilityHit> hits) {
            ExcelAccessibilityOptions options = context.Options;
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef part = ExcelPartRef.Worksheet(sheet);
            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            string sheetName = sheet.Name;

            void Add(OfficeAccessibilitySeverity severity, string code, string message, string? address,
                uint? objectId = null, string? objectName = null, bool isHeuristic = false,
                double? measuredValue = null, double? requiredValue = null) {
                hits.Add(new ExcelAccessibilityHit(new OfficeAccessibilityFinding(severity, code, message,
                    SheetLocation(sheetName, address), sheetIndex, objectId, objectName, isHeuristic, measuredValue, requiredValue),
                    sheetName, address));
            }

            var linkRanges = new List<LinkRange>();
            if (options.CheckMeaningfulLinks && worksheet.Exists) {
                foreach (OfficeXmlNode list in worksheet.Children(spreadsheet, "hyperlinks")) {
                    foreach (OfficeXmlNode link in list.Children(spreadsheet, "hyperlink")) {
                        if (LinkRange.TryParse(link.Attribute("ref"), out LinkRange? range)) linkRanges.Add(range!);
                    }
                }
            }

            // Labels of the linked cells the scan read, keyed by address.
            var hyperlinkCells = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
            SheetScan scan = ScanCells(sheet.GetOrCreateSheetData(), context, linkRanges, hyperlinkCells);
            // A sheet holding only a chart or picture still has content worth naming and showing.
            bool hasContent = scan.HasContent || HasDrawings(part);

            string? state = sheet.SheetEntryMarkup.Attribute("state");
            if (options.CheckHiddenSheets && hasContent && state != null && state != "visible") {
                string kind = state == "veryHidden" ? "very hidden" : "hidden";
                Add(options.Structural, OfficeDiagnosticCodes.AccessibilityHiddenSheetContent,
                    "The worksheet is " + kind + " but has content, so people navigating the visible sheets can miss it.", null);
            }
            if (options.CheckDefaultSheetNames && hasContent && AccessibilityPatterns.DefaultSheetName.IsMatch(sheetName.Trim())) {
                Add(options.Structural, OfficeDiagnosticCodes.AccessibilityDefaultSheetName,
                    "The worksheet keeps the default name '" + sheetName + "', which does not say what it contains.", null);
            }

            if (options.RequireAlternativeText) InspectDrawingAccessibility(part, Add);

            if (options.RequireTableHeaders) {
                foreach (ExcelPartRef tablePart in part.PartsOfKind(ExcelPartKind.Table)) {
                    OfficeXmlNode table = tablePart.Root;
                    if (table.IsNone || table.UInt32Attribute("headerRowCount") != 0U) continue;
                    string name = table.Attribute("displayName") ?? table.Attribute("name") ?? string.Empty;
                    Add(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityMissingTableHeader,
                        "Table '" + name + "' has no header row, so its columns have no names for screen readers.",
                        table.Attribute("ref"), table.UInt32Attribute("id"), name);
                }
            }

            if (options.CheckMergedCells && worksheet.Exists) {
                foreach (OfficeXmlNode list in worksheet.Children(spreadsheet, "mergeCells")) {
                    foreach (OfficeXmlNode merge in list.Children(spreadsheet, "mergeCell")) {
                        string? range = merge.Attribute("ref");
                        if (string.IsNullOrWhiteSpace(range)) continue;
                        Add(options.Structural, OfficeDiagnosticCodes.AccessibilityMergedCells,
                            "Merged cells make sorting, filtering and screen-reader navigation harder.", range);
                    }
                }
            }

            // A linked range with no cell record is empty, but only a complete scan can tell; a cell past
            // MaximumCellCount was never read, so its label is unknown rather than empty.
            if (!scan.Truncated) {
                foreach (LinkRange range in linkRanges) {
                    if (!range.Read && !hyperlinkCells.ContainsKey(range.FirstAddress)) hyperlinkCells[range.FirstAddress] = null;
                }
            }

            foreach (KeyValuePair<string, string?> link in hyperlinkCells) {
                if (OfficeAccessibilityText.IsMeaningfulLinkLabel(link.Value)) continue;
                Add(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityUnclearLinkLabel,
                    string.IsNullOrWhiteSpace(link.Value)
                        ? "The hyperlink cell has no visible text."
                        : "The hyperlink text '" + link.Value!.Trim() + "' does not describe its destination.",
                    link.Key);
            }

            if (options.CheckContrast) {
                foreach (ContrastIssue issue in scan.ContrastIssues) {
                    string ratio = issue.Measured.ToString("0.##", CultureInfo.InvariantCulture);
                    string required = issue.Required.ToString("0.##", CultureInfo.InvariantCulture);
                    string cells = issue.CellCount == 1 ? "The cell" : issue.CellCount.ToString(CultureInfo.InvariantCulture) + " cells with this formatting";
                    Add(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityLowContrast,
                        cells + " have text contrast " + ratio + ":1 against the fill; the selected policy requires at least " + required + ":1.",
                        issue.FirstAddress, measuredValue: issue.Measured, requiredValue: issue.Required);
                }
            }

            if (options.CheckBlankCellLayout) InspectBlankLayout(scan, Add);
        }

        private delegate void AccessibilityAdd(OfficeAccessibilitySeverity severity, string code, string message, string? address,
            uint? objectId = null, string? objectName = null, bool isHeuristic = false,
            double? measuredValue = null, double? requiredValue = null);

        private static void InspectDrawingAccessibility(ExcelPartRef part, AccessibilityAdd add) {
            const int drawingMarkup = OfficeXmlNamespaces.SpreadsheetDrawing;
            OfficeXmlNode drawing = part.Drawings.Root;
            if (drawing.IsNone) return;
            foreach (OfficeXmlNode anchor in drawing.Children()) {
                if (!IsDrawingAnchor(anchor)) continue;
                OfficeXmlNode graphic = default;
                foreach (OfficeXmlNode child in anchor.Children()) {
                    if (child.Is(drawingMarkup, "pic") || child.Is(drawingMarkup, "graphicFrame")
                        || child.Is(drawingMarkup, "sp") || child.Is(drawingMarkup, "grpSp")) {
                        graphic = child;
                        break;
                    }
                }
                if (graphic.IsNone) continue;
                OfficeXmlNode properties = graphic.ContentDescendants(drawingMarkup, "cNvPr").FirstOrDefault();
                if (properties.IsNone || ExcelDrawingAccessibility.IsDecorative(properties)) continue;
                if (!string.IsNullOrWhiteSpace(properties.Attribute("descr")) || !string.IsNullOrWhiteSpace(properties.Attribute("title"))) continue;
                if (graphic.Is(drawingMarkup, "sp") && !string.IsNullOrWhiteSpace(graphic.Child(drawingMarkup, "txBody").InnerText)) continue;

                string kind = graphic.LocalName switch {
                    "pic" => "picture",
                    "sp" => "shape",
                    "grpSp" => "group",
                    _ => DescribeGraphicFrame(graphic.ContentDescendants(OfficeXmlNamespaces.DrawingML, "graphicData").FirstOrDefault().Attribute("uri"))
                };
                add(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityMissingAlternativeText,
                    "The " + kind + " is neither decorative nor described with alternative text.",
                    AnchorAddress(anchor), properties.UInt32Attribute("id"), properties.Attribute("name"));
            }
        }

        private static bool IsDrawingAnchor(OfficeXmlNode element) =>
            element.Is(OfficeXmlNamespaces.SpreadsheetDrawing, "twoCellAnchor")
            || element.Is(OfficeXmlNamespaces.SpreadsheetDrawing, "oneCellAnchor")
            || element.Is(OfficeXmlNamespaces.SpreadsheetDrawing, "absoluteAnchor");

        private static void InspectBlankLayout(SheetScan scan, AccessibilityAdd add) {
            if (!scan.HasContent || scan.Truncated) return;
            foreach ((int start, int end) in BlankRuns(scan.MinRow, scan.MaxRow, scan.Rows)) {
                string range = ExcelA1.CellReference(start, scan.MinColumn) + ":" + ExcelA1.CellReference(end, scan.MaxColumn);
                string rows = start == end ? "Row " + start.ToString(CultureInfo.InvariantCulture)
                    : "Rows " + start.ToString(CultureInfo.InvariantCulture) + "-" + end.ToString(CultureInfo.InvariantCulture);
                add(OfficeAccessibilitySeverity.Warning, OfficeDiagnosticCodes.AccessibilityBlankCellLayout,
                    rows + " are blank inside the data area; blank cells used for spacing make screen readers announce empty cells.",
                    range, isHeuristic: true);
            }
            foreach ((int start, int end) in BlankRuns(scan.MinColumn, scan.MaxColumn, scan.Columns)) {
                string first = ExcelA1.ColumnIndexToLetters(start);
                string last = ExcelA1.ColumnIndexToLetters(end);
                string range = ExcelA1.CellReference(scan.MinRow, start) + ":" + ExcelA1.CellReference(scan.MaxRow, end);
                string columns = start == end ? "Column " + first : "Columns " + first + "-" + last;
                add(OfficeAccessibilitySeverity.Warning, OfficeDiagnosticCodes.AccessibilityBlankCellLayout,
                    columns + " are blank inside the data area; blank cells used for spacing make screen readers announce empty cells.",
                    range, isHeuristic: true);
            }
        }

        private static IEnumerable<(int Start, int End)> BlankRuns(int min, int max, HashSet<int> used) {
            int runStart = 0;
            for (int index = min; index <= max; index++) {
                if (!used.Contains(index)) {
                    if (runStart == 0) runStart = index;
                } else if (runStart != 0) {
                    yield return (runStart, index - 1);
                    runStart = 0;
                }
            }
        }

        private static SheetScan ScanCells(ExcelWorksheetGrid data, ExcelAccessibilityContext context,
            List<LinkRange> linkRanges, Dictionary<string, string?> hyperlinkCells) {
            var scan = new SheetScan();
            var contrastByFormat = new Dictionary<string, ContrastIssue?>(StringComparer.Ordinal);
            var issues = new Dictionary<string, ContrastIssue>(StringComparer.Ordinal);
            int visited = 0;
            uint previousRow = 0;
            foreach (ExcelGridRow row in data.Rows) {
                uint rowIndex = row.RowIndex ?? previousRow + 1;
                previousRow = rowIndex;
                int previousColumn = 0;
                foreach (ExcelGridCell cell in row.Cells()) {
                    if (++visited > context.Options.MaximumCellCount) {
                        scan.Truncated = true;
                        break;
                    }
                    int column = previousColumn + 1;
                    string? reference = cell.Reference;
                    if (!string.IsNullOrEmpty(reference)) {
                        string letters = new string(reference!.TakeWhile(char.IsLetter).ToArray());
                        if (letters.Length > 0) column = ExcelA1.ColumnLettersToIndex(letters);
                    }
                    previousColumn = column;
                    string address = ExcelA1.CellReference((int)rowIndex, column);
                    string? text = context.CellText(cell);
                    if (MarkLinked(linkRanges, (int)rowIndex, column)) {
                        hyperlinkCells[address] = text;
                    } else if (context.Options.CheckMeaningfulLinks && TryReadHyperlinkFormula(cell, out string? label)) {
                        // HYPERLINK(location, friendly_name) shows the cached result, or the friendly name when there is none.
                        hyperlinkCells[address] = cell.ValueText is { Length: > 0 } cached ? cached : label;
                    }
                    if (string.IsNullOrWhiteSpace(text)) continue;

                    scan.Add((int)rowIndex, column);
                    if (!context.Options.CheckContrast) continue;
                    uint style = cell.StyleIndex ?? 0;
                    // Rich-text runs can override the cell font, so each differently formatted run is measured on its own.
                    foreach (OfficeXmlNode run in context.TextRunFormats(cell)) {
                        string key = ExcelAccessibilityContext.FormatKey(style, run);
                        if (!contrastByFormat.TryGetValue(key, out ContrastIssue? template)) {
                            template = context.MeasureContrast(style, run);
                            contrastByFormat[key] = template;
                        }
                        if (template == null) continue;
                        if (issues.TryGetValue(key, out ContrastIssue? issue)) {
                            if (issue.LastAddress != address) issue.CellCount++;
                        } else {
                            issue = new ContrastIssue(template.Measured, template.Required) { FirstAddress = address, CellCount = 1 };
                            issues[key] = issue;
                        }
                        issue.LastAddress = address;
                    }
                }
                if (scan.Truncated) break;
            }
            scan.ContrastIssues.AddRange(issues.Values);
            return scan;
        }

        /// <summary>Reads the visible label of a <c>HYPERLINK("location", "friendly name")</c> formula with literal arguments.</summary>
        /// <remarks>Formulas whose arguments are references or expressions are skipped unless the cell has a cached result.</remarks>
        private static bool TryReadHyperlinkFormula(ExcelGridCell cell, out string? label) {
            label = null;
            string? formula = cell.CellFormula?.Text;
            if (string.IsNullOrWhiteSpace(formula) || formula!.IndexOf("HYPERLINK", StringComparison.OrdinalIgnoreCase) < 0) return false;
            Match match = AccessibilityPatterns.HyperlinkFormula.Match(formula);
            if (match.Success) {
                label = (match.Groups[2].Success ? match.Groups[2].Value : match.Groups[1].Value).Replace("\"\"", "\"");
                return true;
            }
            if (cell.ValueText is not { Length: > 0 }) return false;
            return formula.TrimStart('=', ' ').StartsWith("HYPERLINK", StringComparison.OrdinalIgnoreCase);
        }

        private static string DescribeGraphicFrame(string? uri) {
            if (uri == null) return "object";
            if (uri.IndexOf("chart", StringComparison.OrdinalIgnoreCase) >= 0) return "chart";
            if (uri.EndsWith("/diagram", StringComparison.Ordinal)) return "SmartArt graphic";
            return "object";
        }

        private static string? AnchorAddress(OfficeXmlNode anchor) {
            const int drawingMarkup = OfficeXmlNamespaces.SpreadsheetDrawing;
            OfficeXmlNode from = anchor.Child(drawingMarkup, "from");
            if (from.IsNone) return null;
            if (!int.TryParse(from.ChildText(drawingMarkup, "row"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int row) ||
                !int.TryParse(from.ChildText(drawingMarkup, "col"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int column)) return null;
            return ExcelA1.CellReference(row + 1, column + 1);
        }

        private static bool MarkLinked(List<LinkRange> ranges, int row, int column) {
            bool linked = false;
            foreach (LinkRange range in ranges) {
                if (!range.Contains(row, column)) continue;
                range.Read = true;
                linked = true;
            }
            return linked;
        }

        private static bool HasDrawings(ExcelPartRef part) {
            foreach (OfficeXmlNode anchor in part.Drawings.Root.Children()) {
                if (IsDrawingAnchor(anchor)) return true;
            }
            return false;
        }

        /// <summary>The cells one hyperlink covers; a reference can be a single cell or a range.</summary>
        private sealed class LinkRange {
            private LinkRange(int firstRow, int firstColumn, int lastRow, int lastColumn) {
                FirstRow = firstRow;
                FirstColumn = firstColumn;
                LastRow = lastRow;
                LastColumn = lastColumn;
                FirstAddress = ExcelA1.CellReference(firstRow, firstColumn);
            }

            internal int FirstRow { get; }
            internal int FirstColumn { get; }
            internal int LastRow { get; }
            internal int LastColumn { get; }
            internal string FirstAddress { get; }

            /// <summary>Set when the scan read at least one cell record inside the range.</summary>
            internal bool Read { get; set; }

            internal bool Contains(int row, int column) =>
                row >= FirstRow && row <= LastRow && column >= FirstColumn && column <= LastColumn;

            internal static bool TryParse(string? reference, out LinkRange? range) {
                range = null;
                if (string.IsNullOrWhiteSpace(reference)) return false;
                string text = reference!.Replace("$", string.Empty).Trim();
                if (text.IndexOf(':') >= 0) {
                    if (!ExcelA1.TryParseRange(text, out int r1, out int c1, out int r2, out int c2)) return false;
                    range = new LinkRange(r1, c1, r2, c2);
                    return true;
                }
                if (!ExcelA1.TryParseCellReferenceCoordinates(text, out int row, out int column)) return false;
                range = new LinkRange(row, column, row, column);
                return true;
            }
        }

        private static string SheetLocation(string sheetName, string? address) {
            bool plain = sheetName.Length > 0 && !char.IsDigit(sheetName[0]) && sheetName.All(character => char.IsLetterOrDigit(character) || character == '_');
            string sheet = plain ? sheetName : "'" + sheetName.Replace("'", "''") + "'";
            return string.IsNullOrEmpty(address) ? sheet : sheet + "!" + address;
        }

        private sealed class ExcelAccessibilityHit {
            internal ExcelAccessibilityHit(OfficeAccessibilityFinding finding, string? sheetName, string? address) {
                Finding = finding;
                SheetName = sheetName;
                Address = address;
            }

            internal OfficeAccessibilityFinding Finding { get; }
            internal string? SheetName { get; }
            internal string? Address { get; }
        }

        private sealed class SheetScan {
            internal bool HasContent { get; private set; }
            internal bool Truncated { get; set; }
            internal int MinRow { get; private set; } = int.MaxValue;
            internal int MaxRow { get; private set; }
            internal int MinColumn { get; private set; } = int.MaxValue;
            internal int MaxColumn { get; private set; }
            internal HashSet<int> Rows { get; } = new HashSet<int>();
            internal HashSet<int> Columns { get; } = new HashSet<int>();
            internal List<ContrastIssue> ContrastIssues { get; } = new List<ContrastIssue>();

            internal void Add(int row, int column) {
                HasContent = true;
                Rows.Add(row);
                Columns.Add(column);
                MinRow = Math.Min(MinRow, row);
                MaxRow = Math.Max(MaxRow, row);
                MinColumn = Math.Min(MinColumn, column);
                MaxColumn = Math.Max(MaxColumn, column);
            }
        }

        private sealed class ContrastIssue {
            internal ContrastIssue(double measured, double required) {
                Measured = measured;
                Required = required;
            }

            internal double Measured { get; }
            internal double Required { get; }
            internal string? FirstAddress { get; set; }
            internal string? LastAddress { get; set; }
            internal int CellCount { get; set; }
        }

        private sealed class ExcelAccessibilityContext {
            private readonly OfficeXmlNode[] _sharedStrings;
            private readonly OfficeXmlNode[] _cellFormats;
            private readonly OfficeXmlNode[] _fonts;
            private readonly OfficeXmlNode[] _fills;
            private readonly OfficeXmlNode _palette;
            private readonly ExcelPartRef _theme;

            internal ExcelAccessibilityContext(ExcelPartRef workbook, ExcelAccessibilityOptions options) {
                Options = options;
                _sharedStrings = workbook.WorkbookSharedStrings.Root.Children(OfficeXmlNamespaces.SpreadsheetML, "si").ToList().ToArray();
                OfficeXmlNode styles = ReadWorkbookStyles(workbook);
                _cellFormats = ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(styles, "cellXfs"), "xf").ToArray();
                _fonts = ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(styles, "fonts"), "font").ToArray();
                _fills = ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(styles, "fills"), "fill").ToArray();
                _palette = ExcelStylesheet.IndexedPalette(styles);
                _theme = workbook.Theme;
            }

            internal ExcelAccessibilityOptions Options { get; }

            internal string? CellText(ExcelGridCell cell) {
                ExcelCellValueType? type = cell.ValueType;
                if (type == ExcelCellValueType.InlineString) return cell.InlineString.InnerText;
                string? value = cell.ValueText;
                if (type == ExcelCellValueType.SharedString) {
                    return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int index) &&
                        index >= 0 && index < _sharedStrings.Length ? _sharedStrings[index].InnerText : null;
                }
                if (string.IsNullOrEmpty(value) && cell.CellFormula != null) return "=" + cell.CellFormula.Text;
                return value;
            }

            /// <summary>
            /// Returns the formatting of each text run in the cell: one null entry for plain text that uses the cell font,
            /// or the run properties of every non-empty rich-text run.
            /// </summary>
            internal IEnumerable<OfficeXmlNode> TextRunFormats(ExcelGridCell cell) {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode rich = default;
                ExcelCellValueType? type = cell.ValueType;
                if (type == ExcelCellValueType.InlineString) {
                    return InlineRunFormats(cell.InlineString);
                } else if (type == ExcelCellValueType.SharedString &&
                    int.TryParse(cell.ValueText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int index) &&
                    index >= 0 && index < _sharedStrings.Length) {
                    rich = _sharedStrings[index];
                }
                List<OfficeXmlNode> runs = rich.Children(spreadsheet, "r").ToList()
                    .Where(run => !string.IsNullOrWhiteSpace(run.ChildText(spreadsheet, "t"))).ToList();
                if (runs.Count == 0) return new OfficeXmlNode[] { default };
                return runs.Select(run => run.Child(spreadsheet, "rPr"));
            }

            private static IEnumerable<OfficeXmlNode> InlineRunFormats(OfficeXmlNode inline) {
                var runs = new List<OfficeXmlNode>();
                foreach (OfficeXmlNode run in inline.Children(inline.NamespaceId, "r")) {
                    if (string.IsNullOrWhiteSpace(run.Child(inline.NamespaceId, "t").InnerText)) continue;
                    runs.Add(run.Child(inline.NamespaceId, "rPr"));
                }
                if (runs.Count == 0) runs.Add(default);
                return runs;
            }

            internal static string FormatKey(uint styleIndex, OfficeXmlNode run) =>
                run.IsNone ? styleIndex.ToString(CultureInfo.InvariantCulture)
                    : styleIndex.ToString(CultureInfo.InvariantCulture) + "|" + System.Text.Encoding.UTF8.GetString(run.OuterXml());

            /// <summary>Returns the contrast failure for a cell format and optional run override, or null when it passes or uses default colours.</summary>
            internal ContrastIssue? MeasureContrast(uint styleIndex, OfficeXmlNode run = default) {
                OfficeXmlNode format = styleIndex < _cellFormats.Length ? _cellFormats[styleIndex] : default;
                if (format.IsNone && run.IsNone) return null;
                OfficeXmlNode font = format.UInt32Attribute("fontId") is uint fontId && fontId < _fonts.Length ? _fonts[fontId] : default;
                OfficeXmlNode fill = format.UInt32Attribute("fillId") is uint fillId && fillId < _fills.Length ? _fills[fillId] : default;
                OfficeXmlNode properties = run;
                int ns = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode color = properties.Child(ns, "color");
                OfficeColor? foreground = ResolveColor(color.Exists ? color : ExcelStylesheet.StyleCollection(font, "color"));
                OfficeXmlNode pattern = ExcelStylesheet.StyleCollection(fill, "patternFill");
                OfficeColor? background = pattern.Attribute("patternType") == "solid"
                    ? ResolveColor(ExcelStylesheet.StyleCollection(pattern, "fgColor")) : null;
                if (foreground == null && background == null) return null;

                double size = properties.Child(ns, "sz").DoubleAttribute("val") ?? ExcelStylesheet.StyleCollection(font, "sz").DoubleAttribute("val") ?? 11D;
                OfficeXmlNode boldElement = properties.Child(ns, "b");
                if (boldElement.IsNone) boldElement = ExcelStylesheet.StyleCollection(font, "b");
                bool bold = boldElement.Exists && boldElement.BooleanAttribute("val") != false;
                bool large = size >= 18D || bold && size >= 14D;
                double required = large ? Options.MinimumLargeTextContrastRatio : Options.MinimumTextContrastRatio;
                double measured = OfficeColorContrast.ContrastRatio(foreground ?? OfficeColor.Black, background ?? OfficeColor.White);
                return measured + 0.000001D < required ? new ContrastIssue(measured, required) : null;
            }

            private OfficeColor? ResolveColor(OfficeXmlNode color) {
                if (color.IsNone || color.BooleanAttribute("auto") == true) return null;
                string? argb = ExcelThemeColorResolver.Resolve(color, () => ExcelThemeColorResolver.FindColorScheme(_theme.Root), _palette);
                if (argb == null || argb.Length < 6) return null;
                string rgb = argb.Substring(argb.Length - 6);
                return OfficeColor.TryParseHex("#" + rgb, out OfficeColor parsed) ? parsed : null;
            }
        }
    }
}
