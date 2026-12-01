using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Utilities;
using A = DocumentFormat.OpenXml.Drawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // English plus the default sheet prefixes of the most common Excel display languages.
        private static readonly Regex DefaultSheetNamePattern = new Regex(
            @"^(Sheet|Arkusz|Tabelle|Feuil|Hoja|Foglio|Planilha|Plan|Blad|Blatt|List|Munka|Sayfa|Ark|Лист|Аркуш|Taulukko|Φύλλο)\s?\d+$",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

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

            var context = new ExcelAccessibilityContext(_spreadSheetDocument.WorkbookPart, options);
            IReadOnlyList<ExcelSheet> sheets = Sheets;
            for (int index = 0; index < sheets.Count; index++) {
                InspectSheetAccessibility(sheets[index], index, context, hits);
            }
            return hits;
        }

        private static void InspectSheetAccessibility(ExcelSheet sheet, int sheetIndex, ExcelAccessibilityContext context, List<ExcelAccessibilityHit> hits) {
            ExcelAccessibilityOptions options = context.Options;
            WorksheetPart part = sheet.WorksheetPart;
            Worksheet worksheet = sheet.WorksheetRoot;
            string sheetName = sheet.Name;

            void Add(OfficeAccessibilitySeverity severity, string code, string message, string? address,
                uint? objectId = null, string? objectName = null, bool isHeuristic = false,
                double? measuredValue = null, double? requiredValue = null) {
                hits.Add(new ExcelAccessibilityHit(new OfficeAccessibilityFinding(severity, code, message,
                    SheetLocation(sheetName, address), sheetIndex, objectId, objectName, isHeuristic, measuredValue, requiredValue),
                    sheetName, address));
            }

            var linkRanges = new List<LinkRange>();
            if (options.CheckMeaningfulLinks && worksheet != null) {
                foreach (Hyperlink link in worksheet.Elements<Hyperlinks>().SelectMany(list => list.Elements<Hyperlink>())) {
                    if (LinkRange.TryParse(link.Reference?.Value, out LinkRange? range)) linkRanges.Add(range!);
                }
            }

            // Labels of the linked cells the scan read, keyed by address.
            var hyperlinkCells = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
            SheetScan scan = ScanCells(sheet.GetOrCreateSheetData(), context, linkRanges, hyperlinkCells);
            // A sheet holding only a chart or picture still has content worth naming and showing.
            bool hasContent = scan.HasContent || HasDrawings(part);

            SheetStateValues? state = sheet.SheetElement.State?.Value;
            if (options.CheckHiddenSheets && hasContent && state != null && state.Value != SheetStateValues.Visible) {
                string kind = state.Value == SheetStateValues.VeryHidden ? "very hidden" : "hidden";
                Add(options.Structural, OfficeDiagnosticCodes.AccessibilityHiddenSheetContent,
                    "The worksheet is " + kind + " but has content, so people navigating the visible sheets can miss it.", null);
            }
            if (options.CheckDefaultSheetNames && hasContent && DefaultSheetNamePattern.IsMatch(sheetName.Trim())) {
                Add(options.Structural, OfficeDiagnosticCodes.AccessibilityDefaultSheetName,
                    "The worksheet keeps the default name '" + sheetName + "', which does not say what it contains.", null);
            }

            if (options.RequireAlternativeText) InspectDrawingAccessibility(part, Add);

            if (options.RequireTableHeaders) {
                foreach (TableDefinitionPart tablePart in part.TableDefinitionParts) {
                    Table? table = tablePart.Table;
                    if (table == null || table.HeaderRowCount == null || table.HeaderRowCount.Value != 0) continue;
                    string name = table.DisplayName?.Value ?? table.Name?.Value ?? string.Empty;
                    Add(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityMissingTableHeader,
                        "Table '" + name + "' has no header row, so its columns have no names for screen readers.",
                        table.Reference?.Value, table.Id?.Value, name);
                }
            }

            if (options.CheckMergedCells && worksheet != null) {
                foreach (MergeCell merge in worksheet.Elements<MergeCells>().SelectMany(list => list.Elements<MergeCell>())) {
                    string? range = merge.Reference?.Value;
                    if (string.IsNullOrWhiteSpace(range)) continue;
                    Add(options.Structural, OfficeDiagnosticCodes.AccessibilityMergedCells,
                        "Merged cells make sorting, filtering and screen-reader navigation harder.", range);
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

        private static void InspectDrawingAccessibility(WorksheetPart part, AccessibilityAdd add) {
            Xdr.WorksheetDrawing? drawing = part.DrawingsPart?.WorksheetDrawing;
            if (drawing == null) return;
            foreach (OpenXmlElement anchor in drawing.ChildElements) {
                if (anchor is not (Xdr.TwoCellAnchor or Xdr.OneCellAnchor or Xdr.AbsoluteAnchor)) continue;
                OpenXmlElement? graphic = anchor.ChildElements.FirstOrDefault(child =>
                    child is Xdr.Picture or Xdr.GraphicFrame or Xdr.Shape or Xdr.GroupShape);
                if (graphic == null) continue;
                Xdr.NonVisualDrawingProperties? properties = graphic.Descendants<Xdr.NonVisualDrawingProperties>().FirstOrDefault();
                if (properties == null || ExcelDrawingAccessibility.IsDecorative(OfficeIMO.OpenXml.Internal.OfficeXmlNode.FromSdk(properties))) continue;
                if (!string.IsNullOrWhiteSpace(properties.Description?.Value) || !string.IsNullOrWhiteSpace(properties.Title?.Value)) continue;
                if (graphic is Xdr.Shape shape && !string.IsNullOrWhiteSpace(shape.TextBody?.InnerText)) continue;

                string kind = graphic switch {
                    Xdr.Picture => "picture",
                    Xdr.Shape => "shape",
                    Xdr.GroupShape => "group",
                    _ => DescribeGraphicFrame(graphic.Descendants<A.GraphicData>().FirstOrDefault()?.Uri?.Value)
                };
                add(OfficeAccessibilitySeverity.Error, OfficeDiagnosticCodes.AccessibilityMissingAlternativeText,
                    "The " + kind + " is neither decorative nor described with alternative text.",
                    AnchorAddress(anchor), properties.Id?.Value, properties.Name?.Value);
            }
        }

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
                    foreach (RunProperties? run in context.TextRunFormats(cell)) {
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

        private static readonly Regex HyperlinkFormulaPattern = new Regex(
            "^\\s*=?\\s*HYPERLINK\\s*\\(\\s*\"((?:[^\"]|\"\")*)\"\\s*(?:,\\s*\"((?:[^\"]|\"\")*)\"\\s*)?\\)\\s*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>Reads the visible label of a <c>HYPERLINK("location", "friendly name")</c> formula with literal arguments.</summary>
        /// <remarks>Formulas whose arguments are references or expressions are skipped unless the cell has a cached result.</remarks>
        private static bool TryReadHyperlinkFormula(ExcelGridCell cell, out string? label) {
            label = null;
            string? formula = cell.CellFormula?.Text;
            if (string.IsNullOrWhiteSpace(formula) || formula!.IndexOf("HYPERLINK", StringComparison.OrdinalIgnoreCase) < 0) return false;
            Match match = HyperlinkFormulaPattern.Match(formula);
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

        private static string? AnchorAddress(OpenXmlElement anchor) {
            Xdr.FromMarker? from = anchor.GetFirstChild<Xdr.FromMarker>();
            if (from == null) return null;
            if (!int.TryParse(from.RowId?.Text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int row) ||
                !int.TryParse(from.ColumnId?.Text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int column)) return null;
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

        private static bool HasDrawings(WorksheetPart part) =>
            part.DrawingsPart?.WorksheetDrawing?.ChildElements.Any(anchor => anchor is Xdr.TwoCellAnchor or Xdr.OneCellAnchor or Xdr.AbsoluteAnchor) == true;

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
            private readonly SharedStringItem[] _sharedStrings;
            private readonly OfficeXmlNode[] _cellFormats;
            private readonly OfficeXmlNode[] _fonts;
            private readonly OfficeXmlNode[] _fills;
            private readonly OfficeXmlNode _palette;
            private readonly ExcelPartRef _theme;

            internal ExcelAccessibilityContext(WorkbookPart? workbookPart, ExcelAccessibilityOptions options) {
                Options = options;
                _sharedStrings = workbookPart?.SharedStringTablePart?.SharedStringTable?.Elements<SharedStringItem>().ToArray() ?? Array.Empty<SharedStringItem>();
                ExcelPartRef workbook = ExcelPartRef.FromSdk(workbookPart);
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
            internal IEnumerable<RunProperties?> TextRunFormats(ExcelGridCell cell) {
                OpenXmlElement? rich = null;
                ExcelCellValueType? type = cell.ValueType;
                if (type == ExcelCellValueType.InlineString) {
                    return InlineRunFormats(cell.InlineString);
                } else if (type == ExcelCellValueType.SharedString &&
                    int.TryParse(cell.ValueText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int index) &&
                    index >= 0 && index < _sharedStrings.Length) {
                    rich = _sharedStrings[index];
                }
                List<Run>? runs = rich?.Elements<Run>().Where(run => !string.IsNullOrWhiteSpace(run.Text?.Text)).ToList();
                if (runs == null || runs.Count == 0) return new RunProperties?[] { null };
                return runs.Select(run => run.RunProperties);
            }

            private static IEnumerable<RunProperties?> InlineRunFormats(OfficeXmlNode inline) {
                var runs = new List<RunProperties?>();
                foreach (OfficeXmlNode run in inline.Children(inline.NamespaceId, "r")) {
                    if (string.IsNullOrWhiteSpace(run.Child(inline.NamespaceId, "t").InnerText)) continue;
                    OfficeXmlNode properties = run.Child(inline.NamespaceId, "rPr");
                    runs.Add(properties.Exists ? new RunProperties(System.Text.Encoding.UTF8.GetString(properties.OuterXmlPreservingMarkup())) : null);
                }
                if (runs.Count == 0) runs.Add(null);
                return runs;
            }

            internal static string FormatKey(uint styleIndex, RunProperties? run) =>
                run == null ? styleIndex.ToString(CultureInfo.InvariantCulture) : styleIndex.ToString(CultureInfo.InvariantCulture) + "|" + run.OuterXml;

            /// <summary>Returns the contrast failure for a cell format and optional run override, or null when it passes or uses default colours.</summary>
            internal ContrastIssue? MeasureContrast(uint styleIndex, RunProperties? run = null) {
                OfficeXmlNode format = styleIndex < _cellFormats.Length ? _cellFormats[styleIndex] : default;
                if (format.IsNone && run == null) return null;
                OfficeXmlNode font = format.UInt32Attribute("fontId") is uint fontId && fontId < _fonts.Length ? _fonts[fontId] : default;
                OfficeXmlNode fill = format.UInt32Attribute("fillId") is uint fillId && fillId < _fills.Length ? _fills[fillId] : default;
                OfficeXmlNode properties = OfficeXmlNode.FromSdk(run);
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
