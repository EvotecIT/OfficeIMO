using AngleSharp.Dom;
using OfficeIMO.Html;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Html;

public static partial class HtmlPowerPointConverterExtensions {
    private static double ImportTable(
        IElement tableElement,
        PptCore.PowerPointSlide slide,
        double top,
        HtmlToPowerPointResult result,
        HtmlImportBudget budget,
        HtmlPowerPointExportOptions options,
        HtmlSemanticBlock? semanticBlock = null,
        double? genericWidth = null,
        double? genericHeight = null,
        IReadOnlyList<double>? genericRowHeights = null) {
        if (!budget.TryReserveTableWithShape(out string tableLimit)) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                "A slide table was omitted because the shared import limit was reached.",
                lossKind: OfficeConversionLossKind.Omission, detail: tableLimit);
            return top;
        }

        PowerPointHtmlTableGrid grid = BuildTableGrid(tableElement, budget, result);
        if (grid.Rows == 0 || grid.Columns == 0) {
            return top;
        }

        double fallbackWidth = genericWidth ?? Math.Max(240D, grid.Columns * 150D);
        double fallbackHeight = genericHeight ?? Math.Max(70D, grid.Rows * 34D);
        ReadSemanticShapeGeometry(tableElement, 64D, top, fallbackWidth, fallbackHeight, budget, result,
            out double left, out double tableTop, out double width, out double height);
        PptCore.PowerPointTable table = slide.AddTableAt(grid.Rows,grid.Columns,global::OfficeIMO.OfficeLength.Points(left),global::OfficeIMO.OfficeLength.Points(tableTop),global::OfficeIMO.OfficeLength.Points(width),global::OfficeIMO.OfficeLength.Points(height));
        if (genericRowHeights?.Count == grid.Rows && !tableElement.HasAttribute("data-officeimo-height")) {
            double remaining = Math.Max(0D, height - genericRowHeights.Sum());
            for (int row = 0; row < grid.Rows; row++) {
                table.RowHeight(row,global::OfficeIMO.OfficeLength.Points(genericRowHeights[row] + (row == grid.Rows - 1 ? remaining : 0D)));
            }
        }
        foreach (PowerPointHtmlTableCell cell in grid.Cells) {
            PptCore.PowerPointTableCell targetCell = table.GetCell(cell.Row, cell.Column);
            targetCell.Text = cell.Text;
            if (cell.RowSpan > 1 || cell.ColumnSpan > 1) {
                table.MergeCells(cell.Row, cell.Column, cell.Row + cell.RowSpan - 1, cell.Column + cell.ColumnSpan - 1);
                result.MergedRanges++;
            }
        }

        if (semanticBlock?.Table != null) ApplySemanticTableFormatting(table, semanticBlock.Table, grid.Cells,
            options.NormalizedHyperlinkUrlPolicy ?? options.HyperlinkUrlPolicy);
        foreach (PowerPointHtmlTableCell cell in grid.Cells) {
            TryApplyTargetSemanticRuns(table.GetCell(cell.Row, cell.Column), cell.Element, options.HyperlinkUrlPolicy);
        }

        ApplyShapeTransforms(tableElement, table, budget, result);
        result.Tables++;
        return Math.Max(top + Math.Max(90D, genericHeight ?? grid.Rows * 40D), tableTop + height + 20D);
    }

    private static void ApplySemanticTableFormatting(
        PptCore.PowerPointTable target,
        HtmlSemanticTable source,
        IReadOnlyList<PowerPointHtmlTableCell> layoutCells,
        HtmlUrlPolicy hyperlinkPolicy) {
        int layoutIndex = 0;
        foreach (HtmlSemanticTableRow row in source.Rows) {
            foreach (HtmlSemanticTableCell cell in row.Cells) {
                if (layoutIndex >= layoutCells.Count) return;
                PowerPointHtmlTableCell layoutCell = layoutCells[layoutIndex++];
                PptCore.PowerPointTableCell targetCell = target.GetCell(layoutCell.Row, layoutCell.Column);
                ApplySemanticTableCellFormatting(targetCell, cell, hyperlinkPolicy,
                    target.FirstRow && layoutCell.Row == 0);
            }
        }
    }

    private static void ApplySemanticTableCellFormatting(
        PptCore.PowerPointTableCell targetCell,
        HtmlSemanticTableCell cell,
        HtmlUrlPolicy hyperlinkPolicy,
        bool useHeaderTextColor = false) {
        if (RequiresSemanticTableRunProjection(cell.Runs)) {
            // The lines of a cell stay in one paragraph, separated by line breaks.
            PptCore.PowerPointParagraph paragraph = targetCell.Paragraphs[0];
            List<List<HtmlSemanticRun>> lines = SplitSemanticLines(cell.Runs);
            paragraph.Text = string.Empty;
            ApplySemanticRuns(paragraph, lines[0], hyperlinkPolicy);
            foreach (List<HtmlSemanticRun> line in lines.Skip(1)) {
                paragraph.AddLineBreak();
                foreach (HtmlSemanticRun run in line) ApplySemanticRun(paragraph.AddText(run.Text), run, hyperlinkPolicy);
            }
        }
        if (cell.IsHeader) {
            foreach (PptCore.PowerPointTextRun run in targetCell.Runs) run.Bold = true;
        }
        string fill = NormalizeSemanticColor(cell.Style?.GetValue("background-color"));
        if (fill.Length > 0) targetCell.FillColor = OfficeColor.Parse(fill, OfficeColorSyntax.Hex);
        string color = NormalizeSemanticColor(cell.Style?.GetValue("color"));
        if (global::OfficeIMO.OfficeColor.TryParse(color, OfficeColorSyntax.Hex, out global::OfficeIMO.OfficeColor textColor)) {
            foreach (PptCore.PowerPointTextRun run in targetCell.Runs) run.Color = textColor;
        }
        if (cell.IsHeader && useHeaderTextColor) {
            foreach (PptCore.PowerPointTextRun run in targetCell.Runs) {
                if (run.Hyperlink != null) run.HyperlinkUsesTextColor = true;
            }
        }
        ApplySemanticTableAlignment(targetCell, cell.Style?.GetValue("text-align"),
            string.Equals(cell.Style?.GetValue("direction")?.Trim(), "rtl", StringComparison.OrdinalIgnoreCase));
    }

    private static bool RequiresSemanticTableRunProjection(IReadOnlyList<HtmlSemanticRun> runs) =>
        runs.Count > 1 || runs.Any(run => run.Bold || run.Italic
            || run.UnderlineStyle != OfficeIMO.OfficeTextDecorationStyle.None
            || run.StrikethroughStyle != OfficeIMO.OfficeTextDecorationStyle.None
            || run.Baseline != OfficeIMO.OfficeTextBaseline.Normal
            || !string.IsNullOrWhiteSpace(run.Hyperlink)
            || !string.IsNullOrWhiteSpace(run.Style?.GetValue("color"))
            || !string.IsNullOrWhiteSpace(run.Style?.GetValue("font-family"))
            || !string.IsNullOrWhiteSpace(run.Style?.GetValue("font-size"))
            || run.DataAttributes.ContainsKey("data-officeimo-powerpoint-capitalization"));

    // start and end follow the cell's direction.
    private static void ApplySemanticTableAlignment(PptCore.PowerPointTableCell cell, string? alignment, bool rightToLeft) {
        switch ((alignment ?? string.Empty).Trim().ToLowerInvariant()) {
            case "center":
            case "-webkit-center":
            case "-moz-center":
                cell.HorizontalAlignment = OfficeIMO.OfficeAlignment.Center;
                break;
            case "right":
            case "-webkit-right":
            case "-moz-right":
                cell.HorizontalAlignment = OfficeIMO.OfficeAlignment.Right;
                break;
            case "justify":
            case "justify-all":
                cell.HorizontalAlignment = OfficeIMO.OfficeAlignment.Justify;
                break;
            case "left":
            case "-webkit-left":
            case "-moz-left":
                cell.HorizontalAlignment = OfficeIMO.OfficeAlignment.Left;
                break;
            case "start":
                cell.HorizontalAlignment = rightToLeft ? OfficeIMO.OfficeAlignment.Right : OfficeIMO.OfficeAlignment.Left;
                break;
            case "end":
                cell.HorizontalAlignment = rightToLeft ? OfficeIMO.OfficeAlignment.Left : OfficeIMO.OfficeAlignment.Right;
                break;
        }
    }

    private static PowerPointHtmlTableGrid BuildTableGrid(IElement table, HtmlImportBudget budget, HtmlToPowerPointResult result) {
        int maxTableCells = budget.Limits.MaxTableCells;
        var cells = new List<PowerPointHtmlTableCell>();
        var occupied = new HashSet<long>();
        int rowIndex = 0;
        int rowExtent = 0;
        int columnExtent = 0;

        IReadOnlyDictionary<IElement, int> rowSpans = HtmlAccessibilitySemantics.ResolveTableRowSpans(EnumerateDirectTableRows(table));
        foreach (IElement row in EnumerateDirectTableRows(table)) {
            int columnIndex = 0;
            foreach (IElement element in row.Children.Where(IsPowerPointTableCell)) {
                while (occupied.Contains(GetTableCellKey(rowIndex, columnIndex))) {
                    columnIndex++;
                }

                int rowSpan = rowSpans.TryGetValue(element, out int remainingRows) ? remainingRows : ReadPowerPointSpan(element,
                    HtmlAccessibilitySemantics.GetTableSpanAttributeName(element, "rowspan"), result);
                int columnSpan = ReadPowerPointSpan(element,
                    HtmlAccessibilitySemantics.GetTableSpanAttributeName(element, "colspan"), result);
                if ((long)rowSpan * columnSpan > maxTableCells) {
                    AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                        "An HTML table span exceeded the configured MaxTableCells limit; the span was ignored.", lossKind: OfficeConversionLossKind.Approximation);
                    rowSpan = 1;
                    columnSpan = 1;
                }

                long candidateRowsLong = Math.Max((long)rowExtent, (long)rowIndex + rowSpan);
                long candidateColumnsLong = Math.Max((long)columnExtent, (long)columnIndex + columnSpan);
                if (candidateRowsLong * candidateColumnsLong > maxTableCells) {
                    rowSpan = 1;
                    columnSpan = 1;
                    int candidateRows = Math.Max(rowExtent, rowIndex + 1);
                    int candidateColumns = Math.Max(columnExtent, columnIndex + 1);
                    if ((long)candidateRows * candidateColumns > maxTableCells) {
                        AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                            "HTML table exceeded the configured MaxTableCells limit; remaining cells were skipped.", lossKind: OfficeConversionLossKind.Omission);
                        return new PowerPointHtmlTableGrid(rowExtent, columnExtent, cells);
                    }

                    AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                        "An HTML table span exceeded the configured MaxTableCells limit; the span was ignored.", lossKind: OfficeConversionLossKind.Approximation);
                }

                if (PowerPointSpanOverlaps(occupied, rowIndex, columnIndex, rowSpan, columnSpan)) {
                    AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TableSpanInvalid,
                        "An HTML table cell contained an overlapping span; the span was ignored.", lossKind: OfficeConversionLossKind.Approximation);
                    rowSpan = 1;
                    columnSpan = 1;
                }

                ReservePowerPointSpan(occupied, rowIndex, columnIndex, rowSpan, columnSpan);
                string text = PreserveText(element.TextContent);
                if (!budget.IsMetadataWithinLimit(text, out string metadataLimit)) {
                    AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.SemanticMetadataLimitExceeded,
                        "A slide table cell was imported without text because it exceeded the shared field limit.",
                        lossKind: OfficeConversionLossKind.Omission, detail: metadataLimit);
                    text = string.Empty;
                }
                cells.Add(new PowerPointHtmlTableCell(
                    element,
                    rowIndex,
                    columnIndex,
                    rowSpan,
                    columnSpan,
                    text));
                rowExtent = Math.Max(rowExtent, rowIndex + rowSpan);
                columnExtent = Math.Max(columnExtent, columnIndex + columnSpan);
                columnIndex += columnSpan;
            }

            rowIndex++;
            rowExtent = Math.Max(rowExtent, rowIndex);
            if ((long)Math.Max(1, rowExtent) * Math.Max(1, columnExtent) > maxTableCells) {
                AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TargetLimitExceeded,
                    "HTML table exceeded the configured MaxTableCells limit; remaining rows were skipped.", lossKind: OfficeConversionLossKind.Omission);
                break;
            }
        }

        return new PowerPointHtmlTableGrid(rowExtent, columnExtent, cells);
    }

    private static IEnumerable<IElement> EnumerateDirectTableRows(IElement table) {
        foreach (IElement child in table.Children) {
            if (IsPowerPointTableRow(child)) {
                yield return child;
            } else if (IsElement(child, "thead") || IsElement(child, "tbody") || IsElement(child, "tfoot")
                || HtmlAccessibilitySemantics.HasRole(child, "rowgroup")) {
                foreach (IElement row in child.Children.Where(IsPowerPointTableRow)) {
                    yield return row;
                }
            }
        }
    }

    private static bool IsPowerPointTableRow(IElement element) =>
        IsElement(element, "tr") || HtmlAccessibilitySemantics.HasRole(element, "row");

    private static bool IsPowerPointTableCell(IElement element) =>
        IsElement(element, "th") || IsElement(element, "td")
        || HtmlAccessibilitySemantics.HasRole(element, "cell")
        || HtmlAccessibilitySemantics.HasRole(element, "columnheader")
        || HtmlAccessibilitySemantics.HasRole(element, "rowheader");

    private static int ReadPowerPointSpan(IElement cell, string attributeName, HtmlToPowerPointResult result) {
        string? raw = cell.GetAttribute(attributeName);
        if (string.IsNullOrWhiteSpace(raw)) {
            return 1;
        }

        if (!int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int span) || span <= 0) {
            AddImportDiagnostic(result, HtmlConversionDiagnosticCodes.TableSpanInvalid,
                "An HTML table cell contained an invalid " + attributeName + " value; a span of 1 was used.", lossKind: OfficeConversionLossKind.Approximation);
            return 1;
        }

        return span;
    }

    private static bool PowerPointSpanOverlaps(HashSet<long> occupied, int row, int column, int rowSpan, int columnSpan) {
        for (int currentRow = row; currentRow < row + rowSpan; currentRow++) {
            for (int currentColumn = column; currentColumn < column + columnSpan; currentColumn++) {
                if (occupied.Contains(GetTableCellKey(currentRow, currentColumn))) {
                    return true;
                }
            }
        }

        return false;
    }

    private static void ReservePowerPointSpan(HashSet<long> occupied, int row, int column, int rowSpan, int columnSpan) {
        for (int currentRow = row; currentRow < row + rowSpan; currentRow++) {
            for (int currentColumn = column; currentColumn < column + columnSpan; currentColumn++) {
                occupied.Add(GetTableCellKey(currentRow, currentColumn));
            }
        }
    }

    private static long GetTableCellKey(int row, int column) => ((long)row << 32) | (uint)column;

    private sealed class PowerPointHtmlTableGrid {
        internal PowerPointHtmlTableGrid(int rows, int columns, IReadOnlyList<PowerPointHtmlTableCell> cells) {
            Rows = rows;
            Columns = columns;
            Cells = cells;
        }

        internal int Rows { get; }
        internal int Columns { get; }
        internal IReadOnlyList<PowerPointHtmlTableCell> Cells { get; }
    }

    private sealed class PowerPointHtmlTableCell {
        internal PowerPointHtmlTableCell(IElement element, int row, int column, int rowSpan, int columnSpan, string text) {
            Element = element;
            Row = row;
            Column = column;
            RowSpan = rowSpan;
            ColumnSpan = columnSpan;
            Text = text;
        }

        internal IElement Element { get; }
        internal int Row { get; }
        internal int Column { get; }
        internal int RowSpan { get; }
        internal int ColumnSpan { get; }
        internal string Text { get; }
    }
}
