using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Keeps references to repeated template rows on all copies. Inserting rows moves everything below the block and
    /// stretches ranges that reach past it, but a range that ends on the block still ends on its first copy.
    /// </summary>
    public partial class ExcelSheet {
        /// <summary>The most areas that a range in a defined name can become. Functions have their own limit of arguments.</summary>
        private const int MaximumTemplateNameAreas = 254;
        private const int MaximumTemplateFormulaLength = 8192;

        /// <summary>
        /// Extends the references outside the repeated rows, in every sheet and part that can refer to them. Before the rows
        /// are inserted, this changes nothing and only rejects references that cannot cover all copies.
        /// </summary>
        private void ExtendReferencesToRepeatedRows(TemplateRepetition rows) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            ExcelPartRef mutatedPart = ExcelPartRef.WorksheetForMetadata(this);
            var charts = new HashSet<ExcelPartRef>();
            foreach ((_, ExcelPartRef part) in ReadStructuralWorksheetBindings(workbook)) {
                bool ownSheet = part == mutatedPart;
                ExcelSheet owner = ownSheet ? this : _excelDocument.GetWorksheetForPart(part);
                bool changed = false;
                Func<ExcelGridCell, string?> readFormula = owner.CreateTemplateFormulaReader();
                foreach (ExcelGridRow row in owner.GetOrCreateSheetData().Rows) {
                    if (ownSheet && row.RowIndex is uint index && index >= rows.FirstRow && index <= rows.LastBlockRow) continue;
                    foreach (ExcelGridCell cell in row.MarkupCells) {
                        if (cell.CellFormula is not { } formula || readFormula(cell) is not { Length: > 0 } text) continue;
                        string updated = ExtendFormula(text, rows, ownSheet);
                        if (string.Equals(text, updated, StringComparison.Ordinal)) continue;
                        formula.Text = updated;
                        changed = true;
                    }
                }

                OfficeXmlNode worksheet = owner.WorksheetMetadataRoot;
                if (!ownSheet) {
                    var ruleFormulas = owner.StateRuleFormulasForOtherSheet();
                    try {
                        foreach (OfficeXmlNode formula in ReadOtherWorksheetStructuralFormulas(worksheet)) {
                            changed |= RewriteTemplateReferenceText(formula, text => ExtendFormula(text, rows, ownSheet: false));
                        }
                    } finally {
                        // The check before the rows are inserted can reject a formula.
                        owner.RestoreRuleFormulas(ruleFormulas);
                    }
                }
                changed |= ExtendSparklineData(worksheet, rows, ownSheet);
                if (changed && !ownSheet) owner.SaveWorksheetMetadata();

                foreach (ExcelPartRef table in part.PartsOfKind(ExcelPartKind.Table)) {
                    bool tableChanged = false;
                    bool holdsRows = ownSheet && ExcelA1.TryParseRange(table.Root.Attribute("ref") ?? string.Empty, out int firstRow, out _, out int lastRow, out _)
                        && firstRow <= rows.LastBlockRow && lastRow >= rows.FirstRow;
                    foreach (OfficeXmlNode formula in ReadTableColumnFormulas(table.Root)) {
                        // The formula of a column moves with each row of the table, so only its fixed rows name the same cells for all of them.
                        bool perRow = formula.LocalName != "totalsRowFormula";
                        if (perRow && holdsRows) continue;
                        tableChanged |= RewriteTemplateReferenceText(formula, text => ExtendFormula(text, rows, ownSheet, onlyFixedRows: perRow));
                    }
                    if (tableChanged) table.SaveRoot();
                }
                ExtendChartData(part.Drawings, rows, ownSheet, charts);
            }
            foreach (ExcelPartRef chartsheet in ExcelPartRef.ChartsheetParts(_excelDocument)) {
                ExtendChartData(chartsheet.Drawings, rows, ownSheet: false, charts);
            }

            ExtendDefinedNames(workbook, rows);
            ExtendPivotSources(rows);
            ExtendWorksheetAreas(rows);
        }

        /// <summary>Rejects references that would lose copies, before any row is inserted.</summary>
        private void ValidateTemplateReferenceAreas(TemplateRepetition rows) {
            ExtendReferencesToRepeatedRows(rows);
            Func<ExcelGridCell, string?> readFormula = CreateTemplateFormulaReader();
            for (int templateRow = rows.FirstRow; templateRow <= rows.LastRow; templateRow++) {
                foreach (ExcelGridCell cell in GetOrCreateSheetData().FindRow(templateRow)?.Cells() ?? Array.Empty<ExcelGridCell>()) {
                    if (readFormula(cell) is not { Length: > 0 } text) continue;
                    // Row numbers only grow, so the last line of an item has its longest formula, and in a single row the last item.
                    for (int item = rows.RowCount == 1 ? rows.ItemCount - 1 : 0; item < rows.ItemCount; item++) {
                        RewriteRepeatedFormula(text, rows, item, templateRow, rows.Lines(item, templateRow) - 1);
                    }
                }
            }
        }

        /// <summary>
        /// Reads the formulas of this sheet, also of cells that share the formula of another cell. Inserting rows gives those
        /// their own text, so only the check before it meets them.
        /// </summary>
        private Func<ExcelGridCell, string?> CreateTemplateFormulaReader() {
            IReadOnlyDictionary<ExcelFormulaCell, (int Row, int Column)>? coordinates = null;
            IReadOnlyDictionary<uint, SharedFormulaDefinition>? definitions = null;
            return cell => {
                if (cell.CellFormula is not { } formula) return null;
                if (formula.FormulaType != ExcelFormulaKind.Shared || !string.IsNullOrEmpty(formula.Text)) return formula.Text;
                coordinates ??= BuildEffectiveCellCoordinates();
                definitions ??= BuildSharedFormulaDefinitions(coordinates);
                return ResolveCellFormulaText(WrapFormulaCell(cell), definitions, coordinates);
            };
        }

        private static void ValidateTemplateAreaCount(int count, TemplateReferenceUse use, string reference) {
            if (count > 1 && use is (TemplateReferenceUse.Value or TemplateReferenceUse.Range)) {
                throw new InvalidOperationException(
                    $"'{reference}' covers {count} separate areas of the repeated rows, where its formula, chart or pivot table accepts one range. Refer to all rows of the block, or calculate the value in the block and total it with SUM.");
            }
        }

        private static void ThrowTooManyTemplateAreas(string formula) =>
            throw new InvalidOperationException(
                $"'{formula}' takes cells from more repeated blocks than an Excel formula accepts. Use SUBTOTAL in the block and SUBTOTAL over all of its rows for the total.");

        /// <summary>
        /// Rewrites a formula outside the repeated rows. A range follows all copies of the rows it covers. A single cell
        /// does so only as an argument that a function reads as a range, such as <c>SUM(B2)</c>; <c>B2*2</c> keeps the first copy.
        /// </summary>
        private string ExtendFormula(string formula, TemplateRepetition rows, bool ownSheet, bool onlyFixedRows = false, int maximumLength = MaximumTemplateFormulaLength) =>
            RewriteTemplateReferences(formula, rows, (match, use) =>
                onlyFixedRows && !HasFixedRows(match.Reference) ? match.Text : ExtendReference(match, rows, ownSheet, use), maximumLength);

        private string ExtendReference(ExcelFormulaReferenceCandidate match, TemplateRepetition rows, bool ownSheet, TemplateReferenceUse use) {
            if (match.Reference.Kind == ExcelReferenceKind.Cell && use == TemplateReferenceUse.Value) return match.Text;
            if (!TryReadTemplateRows(match, rows, ownSheet, out int low, out int high)) return match.Text;
            return FormatTemplateAreas(match, rows, ExtendAreas(rows, low, high), use);
        }

        /// <summary>Reads the rows of a reference that ends on the first copy of the repeated rows.</summary>
        private bool TryReadTemplateRows(ExcelFormulaReferenceCandidate match, TemplateRepetition rows, bool ownSheet, out int low, out int high) {
            low = Math.Min(match.Reference.Start.Row, match.Reference.End.Row);
            high = Math.Max(match.Reference.Start.Row, match.Reference.End.Row);
            return match.Reference.Kind != ExcelReferenceKind.WholeColumn
                && !match.HasSpill
                && rows.Contains(high)
                && CanRewriteFormulaReference(match.Reference, Name, ownSheet);
        }

        /// <summary>The areas that hold all copies of the rows from <paramref name="low"/> to <paramref name="high"/>, which lies in the first copy.</summary>
        private static List<(int First, int Last)> ExtendAreas(TemplateRepetition rows, int low, int high) {
            int firstTemplateRow = low < rows.FirstRow ? rows.FirstRow : rows.TemplateRowAt(low);
            List<(int First, int Last)> areas = rows.Areas(firstTemplateRow, rows.TemplateRowAt(high));
            if (low < rows.FirstRow) areas[0] = (low, areas[0].Last);
            return areas;
        }

        private static string FormatTemplateAreas(ExcelFormulaReferenceCandidate match, TemplateRepetition rows, List<(int First, int Last)> areas, TemplateReferenceUse use) {
            if (!rows.Inserted) ValidateTemplateAreaCount(areas.Count, use, match.Text);
            if (use == TemplateReferenceUse.Lookup) return FormatTemplateArea(match, (areas[0].First, areas[areas.Count - 1].Last));
            return string.Join(",", areas.Select(area => FormatTemplateArea(match, area)));
        }

        private static string FormatTemplateArea(ExcelFormulaReferenceCandidate match, (int First, int Last) area) {
            ExcelReference reference = match.Reference;
            if (reference.Kind != ExcelReferenceKind.Cell) {
                bool reversed = reference.Start.Row > reference.End.Row;
                int start = reversed ? area.Last : area.First;
                int end = reversed ? area.First : area.Last;
                return start == reference.Start.Row && end == reference.End.Row ? match.Text : FormatFormulaReference(match, start, end);
            }
            if (area.First == area.Last) {
                return area.First == reference.Start.Row ? match.Text : FormatFormulaReference(match, area.First, area.First);
            }
            return FormatFormulaReference(match, area.First, area.First) + ":" + FormatFormulaReferencePoint(reference.Start, reference.Kind, area.Last);
        }

        private static bool HasFixedRows(ExcelReference reference) => reference.Start.RowAbsolute && reference.End.RowAbsolute;

        /// <summary>
        /// Rewrites a formula that is itself repeated. A relative reference to a repeated row means the same item, and one
        /// to a row above moves along, as when Excel fills a formula down. Rows below the block are shared by all copies.
        /// Rows fixed with <c>$</c> stay on the first copy when a single row repeats, stay inside the item in a block of
        /// several rows, and cover all copies when they name the whole block as a range.
        /// </summary>
        private string RewriteRepeatedFormula(string formula, TemplateRepetition rows, int item, int templateRow, int line) {
            int source = rows.Row(0, templateRow);
            int offset = rows.Row(item, templateRow, line) - source;
            int ownGroup = rows.GroupOf(templateRow);
            bool singleRow = rows.RowCount == 1;
            return RewriteTemplateReferences(formula, rows, (match, use) => {
                ExcelReference reference = match.Reference;
                if (reference.Kind is not (ExcelReferenceKind.Cell or ExcelReferenceKind.Range)) return match.Text;
                if (!CanRewriteFormulaReference(reference, Name)) {
                    int startRow = CopyRow(reference.Start, offset, out bool startChanged);
                    int endRow = CopyRow(reference.End, offset, out bool endChanged);
                    return startChanged || endChanged ? FormatFormulaReference(match, startRow, endRow) : match.Text;
                }

                bool isCell = reference.Kind == ExcelReferenceKind.Cell;
                // B2:B$2 counts from its fixed end, as B$2:B2 does.
                bool reversed = reference.Start.Row > reference.End.Row
                    || reference.Start.Row == reference.End.Row && !reference.Start.RowAbsolute && reference.End.RowAbsolute;
                ExcelReferencePoint low = reversed ? reference.End : reference.Start;
                ExcelReferencePoint high = reversed ? reference.Start : reference.End;
                bool fixedRows = HasFixedRows(reference);
                if (!match.HasSpill && rows.Contains(high.Row) && (!isCell || use != TemplateReferenceUse.Value)) {
                    int highTemplate = rows.TemplateRowAt(high.Row);
                    bool startsBefore = low.Row < rows.FirstRow;
                    int lowTemplate = startsBefore ? rows.FirstRow : rows.TemplateRowAt(low.Row);
                    if (fixedRows && lowTemplate == rows.FirstRow && highTemplate == rows.LastRow) {
                        return FormatTemplateArea(match, (low.Row < rows.FirstRow ? low.Row : rows.FirstRow, rows.End));
                    }
                    bool readsOwnLine = ownGroup >= 0 && (rows.GroupOf(lowTemplate) == ownGroup || rows.GroupOf(highTemplate) == ownGroup);
                    if (!startsBefore && low.RowAbsolute == high.RowAbsolute && (fixedRows || !readsOwnLine)) {
                        return FormatTemplateAreas(match, rows, rows.ItemAreas(item, lowTemplate, highTemplate), use);
                    }
                }

                int targetLow = MapPoint(low);
                int targetHigh = MapPoint(high);
                // A mixed range such as B$2:B4 runs from the first item to this one.
                if (!isCell && ownGroup < 0 && low.RowAbsolute && !high.RowAbsolute && rows.Contains(low.Row)) targetLow = low.Row;
                if (!isCell && rows.Contains(high.Row) && rows.TemplateRowAt(high.Row) is int end && rows.GroupOf(end) != ownGroup) {
                    targetHigh = rows.Row(item, end, rows.Lines(item, end) - 1);
                }
                int targetStart = reversed ? targetHigh : targetLow;
                int targetEnd = reversed ? targetLow : targetHigh;
                return targetStart == reference.Start.Row && targetEnd == reference.End.Row
                    ? match.Text
                    : FormatFormulaReference(match, targetStart, targetEnd);
            });

            int MapPoint(ExcelReferencePoint point) {
                if (point.Row > rows.FirstItemEnd) return point.Row;
                if (point.Row < rows.FirstRow) return CopyRow(point, offset, out _);
                int target = rows.TemplateRowAt(point.Row);
                if (ownGroup >= 0) {
                    if (rows.GroupOf(target) == ownGroup) return rows.Row(item, target, point.RowAbsolute ? 0 : line);
                    int moved = !point.RowAbsolute && target < templateRow ? line * rows.GroupRowCount(templateRow) : 0;
                    return rows.Row(item, target) + moved;
                }
                return rows.Row(point.RowAbsolute && singleRow ? 0 : item, target);
            }
        }

        /// <summary>How a formula uses a reference, which decides what can take its place when its cells are repeated.</summary>
        private enum TemplateReferenceUse {
            /// <summary>Part of an expression, or an argument that takes one value.</summary>
            Value,
            /// <summary>An argument that takes one range.</summary>
            Range,
            /// <summary>An argument that picks cells of a range by a criterion or position, so rows between the copies do no harm.</summary>
            Lookup,
            /// <summary>One of any number of ranges, as in SUM.</summary>
            List
        }

        /// <summary>
        /// Rewrites the references of a formula, telling for each how its function uses it. Before the rows are inserted, it
        /// returns the formula as it is and rejects one that would become more than Excel accepts.
        /// </summary>
        private string RewriteTemplateReferences(string formula, TemplateRepetition rows, Func<ExcelFormulaReferenceCandidate, TemplateReferenceUse, string> rewrite,
            int maximumLength = MaximumTemplateFormulaLength) {
            string rewritten = BuildTemplateFormula(formula, rows, rewrite);
            if (rows.Inserted) return rewritten;
            ValidateTemplateFormulaLength(formula, rewritten, maximumLength);
            return formula;
        }

        private static void ValidateTemplateFormulaLength(string formula, string rewritten, int maximumLength) {
            if (rewritten.Length > maximumLength && rewritten.Length > formula.Length) {
                throw new InvalidOperationException(
                    $"A formula that refers to the repeated rows would become longer than the {maximumLength} characters Excel accepts there: '{formula.Substring(0, Math.Min(formula.Length, 80))}'.");
            }
        }

        private string BuildTemplateFormula(string formula, TemplateRepetition rows, Func<ExcelFormulaReferenceCandidate, TemplateReferenceUse, string> rewrite) {
            if (string.IsNullOrEmpty(formula)) return formula;
            var output = new StringBuilder(formula.Length);
            var calls = new Stack<(string? Function, int Argument, int Start, int Added)>();
            string? function = null;
            char previous = '\0';
            int position = 0;
            foreach (ExcelFormulaSyntaxNode node in ExcelFormulaSyntaxTree.Parse(formula).Nodes) {
                string text = node.Text;
                if (node is ExcelFormulaReferenceSyntax reference) {
                    var match = new ExcelFormulaReferenceCandidate(position, text.Length, text, reference.Reference, text.EndsWith("#", StringComparison.Ordinal));
                    bool isFunction = IsFormulaFunctionReferenceToken(formula, match);
                    bool isArgument = !isFunction && calls.Count > 0 && previous is ('(' or ',')
                        && NextCharacter(formula, position + text.Length) is (',' or ')');
                    TemplateReferenceUse use = isArgument
                        ? ReadArgumentUse(formula, calls.Peek(), match.Reference.Kind == ExcelReferenceKind.Cell)
                        : TemplateReferenceUse.Value;
                    string rewritten = isFunction ? text : rewrite(match, use);
                    if (!rows.Inserted && use == TemplateReferenceUse.List && calls.Count > 0 && rewritten.IndexOf(',') >= 0) {
                        (string? name, int argument, int start, int added) = calls.Pop();
                        calls.Push((name, argument, start, added + ExcelFormulaSyntaxTree.Parse(rewritten).Nodes.OfType<ExcelFormulaReferenceSyntax>().Count() - 1));
                    }
                    output.Append(rewritten);
                    function = isFunction ? text : null;
                    previous = 'x';
                } else {
                    output.Append(text);
                    if (node is ExcelFormulaFunctionSyntax call) {
                        function = call.Name;
                        previous = 'x';
                    } else if (node is ExcelFormulaTextSyntax) {
                        ReadCalls(text);
                    } else {
                        function = null;
                        previous = 'x';
                    }
                }
                position += text.Length;
            }
            return output.ToString();

            void ReadCalls(string text) {
                for (int index = 0; index < text.Length; index++) {
                    char character = text[index];
                    if (char.IsWhiteSpace(character)) continue;
                    if (character is '(' or '{') {
                        calls.Push((character == '(' ? function : null, 0, position + index + 1, 0));
                    } else if (character is ')' or '}') {
                        if (calls.Count > 0 && calls.Pop() is { Added: > 0 } call
                            && call.Argument + 1 + call.Added > (NormalizeTemplateFunctionName(call.Function!) == "TEXTJOIN" ? 254 : 255)) {
                            ThrowTooManyTemplateAreas(formula);
                        }
                    } else if (character == ',' && calls.Count > 0) {
                        (string? name, int argument, int start, int added) = calls.Pop();
                        calls.Push((name, argument + 1, start, added));
                    }
                    function = null;
                    previous = character;
                }
            }
        }

        private static char NextCharacter(string text, int index) {
            while (index < text.Length && char.IsWhiteSpace(text[index])) index++;
            return index < text.Length ? text[index] : '\0';
        }

        private static string NormalizeTemplateFunctionName(string function) {
            string name = function.ToUpperInvariant();
            if (name.StartsWith("_XLFN.", StringComparison.Ordinal)) name = name.Substring(6);
            return name.StartsWith("_XLWS.", StringComparison.Ordinal) ? name.Substring(6) : name;
        }

        private static TemplateReferenceUse ReadArgumentUse(string formula, (string? Function, int Argument, int Start, int Added) call, bool isCell) {
            (string? function, int argument, int start, _) = call;
            if (function == null) return TemplateReferenceUse.Value;
            string name = NormalizeTemplateFunctionName(function);
            switch (name) {
                // Arguments that set how the function works: a sort order, match mode, weekend, delimiter or field.
                case "MATCH": case "XMATCH": case "RANK": case "RANK.EQ": case "RANK.AVG":
                    if (argument != 1) return TemplateReferenceUse.Value;
                    break;
                case "VLOOKUP": case "HLOOKUP":
                    if (argument != 1) return TemplateReferenceUse.Value;
                    break;
                case "LOOKUP": case "XLOOKUP":
                    if (argument is not (1 or 2)) return TemplateReferenceUse.Value;
                    break;
                case "WORKDAY.INTL": case "NETWORKDAYS.INTL":
                    if (argument != 3) return TemplateReferenceUse.Value;
                    break;
                case "TEXTJOIN":
                    if (argument < 2) return TemplateReferenceUse.Value;
                    break;
                case "DSUM": case "DCOUNT": case "DCOUNTA": case "DAVERAGE": case "DMIN": case "DMAX": case "DPRODUCT": case "DGET":
                case "DSTDEV": case "DSTDEVP": case "DVAR": case "DVARP":
                    if (argument == 1) return TemplateReferenceUse.Value;
                    break;
                // Newer names of functions whose old names are known to read ranges.
                case "SKEW.P": case "MODE.MULT":
                    return TemplateReferenceUse.List;
                case "COVARIANCE.P": case "COVARIANCE.S": case "CHISQ.TEST": case "F.TEST": case "T.TEST":
                    return argument < 2 ? TemplateReferenceUse.Range : TemplateReferenceUse.Value;
                case "FORECAST.LINEAR": case "FORECAST.ETS": case "FORECAST.ETS.CONFINT":
                    return argument is 1 or 2 ? TemplateReferenceUse.Range : TemplateReferenceUse.Value;
                case "FORECAST.ETS.SEASONALITY": case "FORECAST.ETS.STAT":
                    return argument < 2 ? TemplateReferenceUse.Range : TemplateReferenceUse.Value;
                case "Z.TEST": case "PERCENTRANK.INC": case "PERCENTRANK.EXC":
                    return argument == 0 ? TemplateReferenceUse.Range : TemplateReferenceUse.Value;
                // These take a cell for its position, not for the values of a list.
                case "INDEX":
                    return isCell || argument != 0 ? TemplateReferenceUse.Value : TemplateReferenceUse.Lookup;
                case "OFFSET": case "CELL": case "AREAS": case "ISREF": case "GETPIVOTDATA": case "PHONETIC":
                    return TemplateReferenceUse.Value;
                case "AGGREGATE":
                    if (argument < 2) return TemplateReferenceUse.Value;
                    // Functions 1 to 13 take any number of ranges; 14 to 19, such as LARGE, take one range and a position in it.
                    int end = formula.IndexOf(',', start);
                    if (double.TryParse(formula.Substring(start, end - start).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                        && number is >= 1 and < 14) return TemplateReferenceUse.List;
                    return argument == 2 ? TemplateReferenceUse.Range : TemplateReferenceUse.Value;
            }
            if (!ReducesRange(name, argument)) return TemplateReferenceUse.Value;
            switch (name) {
                case "SUM": case "SUMSQ": case "PRODUCT": case "SUBTOTAL": case "COUNT": case "COUNTA":
                case "AVERAGE": case "AVERAGEA": case "MIN": case "MINA": case "MAX": case "MAXA": case "MEDIAN":
                case "MODE": case "MODE.SNGL": case "GEOMEAN": case "HARMEAN": case "AVEDEV": case "DEVSQ": case "SKEW": case "KURT":
                case "STDEV": case "STDEVA": case "STDEVP": case "STDEVPA": case "STDEV.S": case "STDEV.P":
                case "VAR": case "VARA": case "VARP": case "VARPA": case "VAR.S": case "VAR.P":
                case "AND": case "OR": case "XOR": case "GCD": case "LCM": case "CONCAT": case "TEXTJOIN": case "NPV":
                    return TemplateReferenceUse.List;
                case "SUMIF": case "SUMIFS": case "COUNTIF": case "COUNTIFS": case "AVERAGEIF": case "AVERAGEIFS": case "MINIFS": case "MAXIFS":
                case "MATCH": case "XMATCH": case "LOOKUP": case "VLOOKUP": case "HLOOKUP": case "XLOOKUP":
                    return TemplateReferenceUse.Lookup;
                default:
                    return TemplateReferenceUse.Range;
            }
        }

        private static bool RewriteTemplateReferenceText(OfficeXmlNode node, Func<string, string> rewrite) {
            string text = node.Exists ? node.InnerText : string.Empty;
            if (text.Length == 0) return false;
            string updated = rewrite(text);
            if (string.Equals(text, updated, StringComparison.Ordinal)) return false;
            node.SetInnerText(updated);
            return true;
        }

        private void ExtendChartData(ExcelPartRef drawings, TemplateRepetition rows, bool ownSheet, HashSet<ExcelPartRef> visited) {
            foreach ((_, ExcelPartRef chart) in drawings.Parts) {
                if (chart.Kind is not (ExcelPartKind.Chart or ExcelPartKind.ExtendedChart) || !visited.Add(chart)) continue;
                bool changed = false;
                foreach (OfficeXmlNode formula in ExcelDocument.ReadSchemaFormulaLeaves(chart.Root)) {
                    // A title or series name shows one cell.
                    if (formula.Parent.LocalName == "txData" || formula.Parent.Parent.LocalName == "tx") continue;
                    if (!RewriteTemplateReferenceText(formula, text => ExtendDataFormula(text, rows, ownSheet))) continue;
                    InvalidateChartFormulaCache(formula);
                    changed = true;
                }
                if (changed) chart.SaveRoot();
            }
        }

        private bool ExtendSparklineData(OfficeXmlNode worksheet, TemplateRepetition rows, bool ownSheet) {
            bool changed = false;
            foreach (OfficeXmlNode sparkline in FindSparklineGroups(worksheet).SelectMany(FindSparklines)) {
                changed |= RewriteTemplateReferenceText(sparkline.Child(ExcelFormulaNamespace, "f"), text => ExtendDataFormula(text, rows, ownSheet));
            }
            return changed;
        }

        /// <summary>Extends chart data that runs down a column. A series along the repeated row shows that row only.</summary>
        private string ExtendDataFormula(string formula, TemplateRepetition rows, bool ownSheet) =>
            RewriteTemplateReferences(formula, rows, (match, _) =>
                match.Reference.Start.Row == match.Reference.End.Row && match.Reference.Start.Column != match.Reference.End.Column
                    ? match.Text
                    : ExtendReference(match, rows, ownSheet, TemplateReferenceUse.Range));

        private void ExtendDefinedNames(ExcelPartRef workbook, TemplateRepetition rows) {
            int sheetIndex = ReadStructuralWorksheetIndex(workbook);
            bool changed = false;
            foreach (OfficeXmlNode name in workbook.Root.Child(WorksheetMarkup, "definedNames").Children(WorksheetMarkup, "definedName")) {
                // Rows that print on every page are headings, not the list below them.
                if (string.Equals(name.Attribute("name"), "_xlnm.Print_Titles", StringComparison.OrdinalIgnoreCase)) continue;
                bool ownSheet = sheetIndex >= 0 && name.UInt32Attribute("localSheetId") == (uint)sheetIndex;
                bool isPrintArea = string.Equals(name.Attribute("name"), "_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase);
                changed |= RewriteTemplateReferenceText(name, text => {
                    bool standsForAreas = ExcelFormulaSyntaxTree.Parse(text).Nodes.All(static node => node is ExcelFormulaReferenceSyntax || node.Text.Trim() is "," or "");
                    // A name can stand for several areas. As a print area, each would get its own page, so that one spans all copies.
                    return RewriteTemplateReferences(text, rows, (match, use) => {
                        if (isPrintArea) return ExtendReference(match, rows, ownSheet, TemplateReferenceUse.Lookup);
                        if (!standsForAreas || match.Reference.Kind == ExcelReferenceKind.Cell) return ExtendReference(match, rows, ownSheet, use);
                        if (!rows.Inserted && TryReadTemplateRows(match, rows, ownSheet, out int low, out int high)
                            && ExtendAreas(rows, low, high).Count > MaximumTemplateNameAreas) ThrowTooManyTemplateAreas(text);
                        return ExtendReference(match, rows, ownSheet, TemplateReferenceUse.List);
                    });
                });
            }
            if (changed) workbook.SaveRoot();
        }

        private int ReadStructuralWorksheetIndex(ExcelPartRef workbook) =>
            workbook.Root.Child(WorksheetMarkup, "sheets").Children(WorksheetMarkup, "sheet").ToList()
                .FindIndex(sheet => string.Equals(sheet.Attribute("name"), Name, StringComparison.OrdinalIgnoreCase));

        private void ExtendPivotSources(TemplateRepetition rows) {
            foreach (ExcelPartRef cachePart in GetWorkbookPivotCacheDefinitionParts()) {
                PivotXml.WorksheetSource? source = cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()?.CacheSource?.WorksheetSource;
                if (source?.Reference is not string reference
                    || !string.IsNullOrWhiteSpace(source.Id)
                    || !string.Equals(source.Sheet, Name, StringComparison.OrdinalIgnoreCase)) continue;
                string updated = ExtendReferenceList(reference, rows, TemplateReferenceUse.Range);
                if (string.Equals(reference, updated, StringComparison.Ordinal)) continue;
                source.Reference = updated;
                InvalidatePivotCacheAfterStructuralEdit(cachePart, recordCount: null);
            }
        }

        /// <summary>Extends the areas of this sheet's rules, validations, filter and protection, and the formulas of its rules.</summary>
        private void ExtendWorksheetAreas(TemplateRepetition rows) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            bool split = false;
            foreach (OfficeXmlNode formatting in SelectedWorksheetMetadataChildren(worksheet, "conditionalFormatting").ToList()) {
                string references = formatting.Attribute("sqref") ?? string.Empty;
                bool repeated = ExtendAreaAttribute(formatting, "sqref", rows, TemplateReferenceUse.List);
                foreach (OfficeXmlNode formula in ReadConditionalFormattingFormulas(formatting)) ExtendRuleFormula(formula, repeated);
                foreach (OfficeXmlNode threshold in ReadConditionalFormattingFormulaThresholds(formatting)) {
                    if (threshold.Attribute("val") is not { Length: > 0 } value) continue;
                    string updated = ExtendFormula(value, rows, ownSheet: true, onlyFixedRows: repeated);
                    if (!string.Equals(value, updated, StringComparison.Ordinal)) threshold.SetAttribute("val", updated);
                }
                if (repeated) split |= SplitRepeatedConditionalFormatting(formatting, references, rows, extended: false);
            }
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(ExcelExtensionUris.ConditionalFormatting, "conditionalFormattings")) {
                foreach (OfficeXmlNode formatting in group.Children().ToList()) {
                    if (!formatting.Is(Spreadsheet2010Namespace, "conditionalFormatting")) continue;
                    string references = formatting.Child(ExcelFormulaNamespace, "sqref").InnerText;
                    bool repeated = ExtendAreaText(formatting.Child(ExcelFormulaNamespace, "sqref"), rows);
                    foreach (OfficeXmlNode formula in ReadOffice2010ConditionalFormattingFormulas(formatting)) ExtendRuleFormula(formula, repeated);
                    if (repeated) split |= SplitRepeatedConditionalFormatting(formatting, references, rows, extended: true);
                }
            }
            if (split) RepairConditionalFormattingPriorities();

            foreach (OfficeXmlNode validation in worksheet.Child(spreadsheet, "dataValidations").Children(spreadsheet, "dataValidation").ToList()) {
                string references = validation.Attribute("sqref") ?? string.Empty;
                bool repeated = ExtendAreaAttribute(validation, "sqref", rows, TemplateReferenceUse.List);
                ExtendRuleFormula(validation.Child(spreadsheet, "formula1"), repeated, MaxDataValidationFormulaLength);
                ExtendRuleFormula(validation.Child(spreadsheet, "formula2"), repeated, MaxDataValidationFormulaLength);
                if (repeated) SplitRepeatedValidation(validation, references, rows, extended: false);
            }
            foreach (OfficeXmlNode group in ReadWorksheetExtensionGroups(ExcelExtensionUris.DataValidation, "dataValidations")) {
                foreach (OfficeXmlNode validation in group.Children().ToList()) {
                    if (!validation.Is(Spreadsheet2010Namespace, "dataValidation")) continue;
                    string references = validation.Child(ExcelFormulaNamespace, "sqref").InnerText;
                    bool repeated = ExtendAreaText(validation.Child(ExcelFormulaNamespace, "sqref"), rows);
                    ExtendRuleFormula(validation.Child(Spreadsheet2010Namespace, "formula1").Child(ExcelFormulaNamespace, "f"), repeated, MaxDataValidationFormulaLength);
                    ExtendRuleFormula(validation.Child(Spreadsheet2010Namespace, "formula2").Child(ExcelFormulaNamespace, "f"), repeated, MaxDataValidationFormulaLength);
                    if (repeated) SplitRepeatedValidation(validation, references, rows, extended: true);
                }
            }

            foreach (OfficeXmlNode filter in WorksheetAutoFilters(worksheet)) ExtendAreaAttribute(filter, "ref", rows, TemplateReferenceUse.Lookup);
            foreach (OfficeXmlNode range in worksheet.Child(spreadsheet, "protectedRanges").Children(spreadsheet, "protectedRange"))
                ExtendAreaAttribute(range, "sqref", rows, TemplateReferenceUse.List);
            foreach (OfficeXmlNode ignored in worksheet.Child(spreadsheet, "ignoredErrors").Children(spreadsheet, "ignoredError"))
                ExtendAreaAttribute(ignored, "sqref", rows, TemplateReferenceUse.List);

            // Relative references of a rule on the repeated rows count from its origin. They fit every copy unless the
            // rule is split because its copies have different numbers of lines.
            void ExtendRuleFormula(OfficeXmlNode formula, bool repeated, int maximumLength = MaximumTemplateFormulaLength) =>
                RewriteTemplateReferenceText(formula, text => ExtendFormula(text, rows, ownSheet: true, onlyFixedRows: repeated, maximumLength));
        }

        private bool ExtendAreaAttribute(OfficeXmlNode node, string attribute, TemplateRepetition rows, TemplateReferenceUse use) {
            if (node.Attribute(attribute) is not { Length: > 0 } references) return false;
            string updated = ExtendReferenceList(references, rows, use);
            if (!string.Equals(references, updated, StringComparison.Ordinal)) node.SetAttribute(attribute, updated);
            return TryGetRuleOrigin(references, out var origin) && rows.Contains(origin.Row);
        }

        private bool ExtendAreaText(OfficeXmlNode node, TemplateRepetition rows) {
            string references = node.Exists ? node.InnerText : string.Empty;
            if (references.Length == 0) return false;
            string updated = ExtendReferenceList(references, rows, TemplateReferenceUse.List);
            if (!string.Equals(references, updated, StringComparison.Ordinal)) node.SetInnerText(updated);
            return TryGetRuleOrigin(references, out var origin) && rows.Contains(origin.Row);
        }

        private static string ExtendReferenceList(string references, TemplateRepetition rows, TemplateReferenceUse use) {
            var updated = new List<string>();
            bool changed = false;
            foreach (ReferenceListPart part in SplitReferenceList(references)) {
                if (!TryParseReference(part, out var bounds) || !rows.Contains(bounds.r2)) {
                    updated.Add(part.ToString());
                    continue;
                }
                List<(int First, int Last)> areas = ExtendAreas(rows, bounds.r1, bounds.r2);
                if (!rows.Inserted && use != TemplateReferenceUse.List) ValidateTemplateAreaCount(areas.Count, use, part.ToString());
                if (use == TemplateReferenceUse.Lookup) areas = new List<(int First, int Last)> { (areas[0].First, areas[areas.Count - 1].Last) };
                if (!rows.Inserted || areas.Count == 1 && areas[0] == (bounds.r1, bounds.r2)) {
                    updated.Add(part.ToString());
                    continue;
                }
                changed = true;
                updated.AddRange(areas.Select(area => ToReference(area.First, bounds.c1, area.Last, bounds.c2)));
            }
            return changed ? string.Join(" ", updated) : references;
        }

        /// <summary>Gives every copy the merged cells of the template rows.</summary>
        private void CopyRepeatedMerges(TemplateRepetition rows) {
            OfficeXmlNode merges = WorksheetMetadataRoot.Child(WorksheetMarkup, "mergeCells");
            if (merges.IsNone) return;

            var added = new List<string>();
            foreach (OfficeXmlNode merge in merges.Children(WorksheetMarkup, "mergeCell").ToList()) {
                if (merge.Attribute("ref") is not string reference
                    || !TryParseReference(reference, out var bounds)
                    || !rows.Contains(bounds.r1) || !rows.Contains(bounds.r2)) continue;
                int first = rows.TemplateRowAt(bounds.r1);
                int last = rows.TemplateRowAt(bounds.r2);
                bool repeatsWithLines = rows.GroupOf(first) >= 0 && rows.GroupOf(first) == rows.GroupOf(last);
                for (int item = 0; item < rows.ItemCount; item++) {
                    int lines = repeatsWithLines ? rows.Lines(item, first) : 1;
                    for (int line = 0; line < lines; line++) {
                        if (item == 0 && line == 0) continue;
                        int lastLine = repeatsWithLines ? line : rows.Lines(item, last) - 1;
                        added.Add(ToReference(rows.Row(item, first, line), bounds.c1, rows.Row(item, last, lastLine), bounds.c2));
                    }
                }
            }
            if (added.Count == 0) return;

            foreach (string reference in added) {
                OfficeXmlNode merge = merges.CreateElement(WorksheetMarkup, "mergeCell");
                merge.SetAttribute("ref", reference);
                merges.Append(merge);
            }
            merges.SetUInt32Attribute("count", (uint)merges.Children(WorksheetMarkup, "mergeCell").Count);
            InvalidateMergeReferenceIndex();
        }
    }
}
