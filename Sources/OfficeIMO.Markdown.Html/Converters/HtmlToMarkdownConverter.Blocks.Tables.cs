using AngleSharp.Dom;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using System.Globalization;

namespace OfficeIMO.Markdown.Html;

internal sealed partial class HtmlToMarkdownConverter {
    private static TableBlock ConvertTableElement(IElement element, ConversionContext context) {
        var table = new TableBlock();
        bool headerWritten = false;
        IElement? headerGroup = null;
        bool explicitHeaderGroup = false;
        int firstRowBelowHeader = 0;
        IElement? rowGroup = null;
        var groupRows = new List<List<TableCell>>();
        var headerCells = new List<TableCell>();
        var rowCells = new List<IReadOnlyList<TableCell>>();
        var columnAlignments = new List<OfficeAlignment?>();
        var columnWidthPoints = new List<double?>();
        var columnWidthWeights = new List<double?>();
        int maxExpandedColumns = context.Options.MaxTableExpandedColumns;
        CaptureColumnGroupAlignments(element, context, columnAlignments, maxExpandedColumns: maxExpandedColumns);
        CaptureColumnGroupWidths(element, context, columnWidthPoints, columnWidthWeights, maxExpandedColumns: maxExpandedColumns);
        var activeRowSpans = new List<int>();
        var cells = new List<IElement>();

        foreach (var row in EnumerateTableRows(element, context)) {
            cells.Clear();
            bool allHeaderCells = CollectRowCells(row, context, cells);
            if (!ReferenceEquals(row.ParentElement, rowGroup)) {
                EndRowGroup(groupRows, activeRowSpans);
                rowGroup = row.ParentElement;
            }

            // A row without cells of its own shows nothing, but it still takes its place under the merged cells that reach into it.
            if (cells.Count == 0 && !activeRowSpans.Exists(static remaining => remaining > 0)) {
                continue;
            }

            bool isHeaderRow = !headerWritten && allHeaderCells && cells.Count > 0;
            var renderedCells = new List<string>(cells.Count);
            var structuredCells = new List<TableCell>(cells.Count);
            int logicalColumn = 0;
            for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                while (logicalColumn < activeRowSpans.Count && activeRowSpans[logicalColumn] > 0) {
                    logicalColumn++;
                }

                if (logicalColumn >= maxExpandedColumns) {
                    table.SkippedColumnCount += cells.Count - cellIndex;
                    break;
                }

                var cell = cells[cellIndex];
                int parsedColumnSpan = ParseCellSpan(cell.GetLowerCaseNamedAttribute("colspan"));
                int columnSpan = Math.Min(parsedColumnSpan, maxExpandedColumns - logicalColumn);
                if (columnSpan <= 0) {
                    table.SkippedColumnCount += cells.Count - cellIndex;
                    break;
                }

                if (parsedColumnSpan > columnSpan) {
                    table.SkippedColumnCount += parsedColumnSpan - columnSpan;
                }

                var structuredCell = ConvertTableCell(cell, context);
                structuredCell.ColumnSpan = columnSpan;
                OfficeAlignment? cellAlignment = structuredCell.Alignment;
                structuredCells.Add(structuredCell);
                renderedCells.Add(RenderTableCellToMarkdown(structuredCell));
                CaptureSpannedColumnAlignment(columnAlignments, logicalColumn, structuredCell.ColumnSpan, cellAlignment, replaceExisting: isHeaderRow, maxExpandedColumns: maxExpandedColumns);
                CaptureSpannedColumnWidth(columnWidthPoints, columnWidthWeights, logicalColumn, structuredCell.ColumnSpan, ParseColumnWidth(cell), replaceExisting: false, maxExpandedColumns: maxExpandedColumns);
                UpdateActiveCellRowSpans(activeRowSpans, logicalColumn, structuredCell.ColumnSpan, structuredCell.RowSpan);
                logicalColumn += Math.Max(1, structuredCell.ColumnSpan);
            }

            DecrementActiveCellRowSpans(activeRowSpans);
            groupRows.Add(structuredCells);
            if (isHeaderRow) {
                firstRowBelowHeader = rowCells.Count;
                if (firstRowBelowHeader == 0) headerGroup = rowGroup;
                explicitHeaderGroup = rowGroup != null && HasEffectiveTagName(rowGroup, context, "THEAD");
                foreach (var value in renderedCells) {
                    table.HeaderList.Add(value);
                }
                headerCells.AddRange(structuredCells);
                headerWritten = true;
            } else {
                // The header ends with its row group. Without a thead it also ends at the first row with a data cell.
                if (!ReferenceEquals(rowGroup, headerGroup) || !explicitHeaderGroup && !allHeaderCells) headerGroup = null;
                if (headerGroup != null) table.AdditionalHeaderRowCount++;
                table.RowList.Add(renderedCells);
                rowCells.Add(structuredCells);
            }
        }

        EndRowGroup(groupRows, activeRowSpans);
        if (!headerWritten && table.Rows.Count > 0) {
            var firstRow = table.Rows[0];
            table.RowList.RemoveAt(0);
            var firstStructuredRow = rowCells[0];
            rowCells.RemoveAt(0);
            foreach (var value in firstRow) {
                table.HeaderList.Add(value);
            }
            headerCells.AddRange(firstStructuredRow);
        }

        // A table of header rows only keeps the ones below the first as its content.
        if (table.AdditionalHeaderRowCount == table.Rows.Count) table.AdditionalHeaderRowCount = 0;
        SplitTallHeaderCells(headerCells, rowCells, table.RowList, firstRowBelowHeader, table.AdditionalHeaderRowCount);

        ApplyColumnAlignments(table, columnAlignments);
        ApplyColumnWidths(table, columnWidthPoints, columnWidthWeights);
        table.SetOwnedStructuredCells(headerCells, rowCells, table.ComputeContentSignature());

        return table;
    }

    private static bool CollectRowCells(IElement row, ConversionContext context, List<IElement> cells) {
        bool allHeaderCells = true;
        var childNodes = row.ChildNodes;
        for (int i = 0; i < childNodes.Length; i++) {
            if (childNodes[i] is not IElement child) {
                continue;
            }

            if (HasEffectiveTagName(child, context, "TD")) {
                allHeaderCells = false;
            } else if (!HasEffectiveTagName(child, context, "TH")) {
                continue;
            }

            cells.Add(child);
        }

        return allHeaderCells;
    }

    private static TableCell ConvertTableCell(IElement cell, ConversionContext context) {
        TableCell result = CreateTableCell(cell, context);
        // Most cells have no attributes, and the formatting is read from attributes only.
        if (cell.Attributes.Length == 0) {
            return result;
        }

        result.Alignment = ParseAlignment(cell);
        result.RowSpan = ParseCellSpan(cell.GetLowerCaseNamedAttribute("rowspan"));
        string? style = cell.GetLowerCaseNamedAttribute("style");
        if (string.IsNullOrWhiteSpace(style)) {
            return result;
        }

        result.FillColor = ToOfficeColor(ParseBackgroundColor(style));
        result.TextColor = ToOfficeColor(ParseTextColor(style));
        result.Bold = ParseFontWeightBold(style);
        result.Italic = ParseFontStyleItalic(style);
        result.Underline = ParseTextDecoration(style, "underline");
        result.Strikethrough = ParseTextDecoration(style, "line-through");
        return result;
    }

    // A merged cell ends with its row group.
    private static void EndRowGroup(List<List<TableCell>> rows, List<int> activeRowSpans) {
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            foreach (TableCell cell in rows[rowIndex]) cell.RowSpan = Math.Min(cell.RowSpan, rows.Count - rowIndex);
        }

        rows.Clear();
        activeRowSpans.Clear();
    }

    // The first header row stands alone in the table model, and merged cells of the header rows below it end with the header.
    // The rows that a shortened cell covered get an empty cell, so that their own cells keep their columns.
    private static void SplitTallHeaderCells(List<TableCell> headerCells, List<IReadOnlyList<TableCell>> rowCells, List<IReadOnlyList<string>> rowTexts, int firstRow, int additionalHeaderRows) {
        // Per column, the first row that a shortened cell didn't cover.
        var uncoveredFrom = new List<int>();
        int headerEnd = firstRow + additionalHeaderRows;
        int lastRow = headerEnd;
        int headerColumn = 0;
        foreach (TableCell cell in headerCells) {
            Shorten(cell, headerColumn, firstRow - 1, firstRow);
            headerColumn += cell.ColumnSpan;
        }

        var activeRowSpans = new List<int>();
        for (int rowIndex = firstRow; rowIndex < Math.Min(lastRow, rowCells.Count); rowIndex++) {
            var cells = new List<TableCell>();
            var texts = new List<string>();
            int next = 0;
            for (int column = 0; next < rowCells[rowIndex].Count || column < uncoveredFrom.Count;) {
                if (column < activeRowSpans.Count && activeRowSpans[column] > 0) {
                    column++;
                } else if (column < uncoveredFrom.Count && uncoveredFrom[column] > rowIndex) {
                    cells.Add(new TableCell());
                    texts.Add(string.Empty);
                    column++;
                } else if (next == rowCells[rowIndex].Count) {
                    column++;
                } else {
                    TableCell cell = rowCells[rowIndex][next];
                    cells.Add(cell);
                    texts.Add(rowTexts[rowIndex][next++]);
                    if (rowIndex < headerEnd) Shorten(cell, column, rowIndex, headerEnd);
                    UpdateActiveCellRowSpans(activeRowSpans, column, cell.ColumnSpan, cell.RowSpan);
                    column += cell.ColumnSpan;
                }
            }

            DecrementActiveCellRowSpans(activeRowSpans);
            rowCells[rowIndex] = cells;
            rowTexts[rowIndex] = texts;
        }

        void Shorten(TableCell cell, int column, int rowIndex, int end) {
            int covered = rowIndex + cell.RowSpan;
            if (covered <= end) return;
            while (uncoveredFrom.Count < column + cell.ColumnSpan) uncoveredFrom.Add(0);
            for (int offset = 0; offset < cell.ColumnSpan; offset++) uncoveredFrom[column + offset] = covered;
            lastRow = Math.Max(lastRow, covered);
            cell.RowSpan = end - rowIndex;
        }
    }

    private static void CaptureColumnAlignment(List<OfficeAlignment?> alignments, int columnIndex, OfficeAlignment? alignment, bool replaceExisting) {
        while (alignments.Count <= columnIndex) {
            alignments.Add(null);
        }

        if (alignment == null) {
            return;
        }

        if (replaceExisting || alignments[columnIndex] == null) {
            alignments[columnIndex] = alignment;
        }
    }

    private static void CaptureColumnGroupAlignments(IElement table, ConversionContext context, List<OfficeAlignment?> alignments, int maxExpandedColumns) {
        int columnIndex = 0;
        foreach (var child in table.Children) {
            if (HasEffectiveTagName(child, context, "COLGROUP")) {
                var colElements = child.Children
                    .Where(col => HasEffectiveTagName(col, context, "COL"))
                    .ToList();
                var groupAlignment = ParseAlignment(child);
                if (colElements.Count == 0) {
                    columnIndex = CaptureSpannedColumnAlignment(alignments, columnIndex, child, groupAlignment, replaceExisting: false, maxExpandedColumns: maxExpandedColumns);
                    continue;
                }

                foreach (var col in colElements) {
                    var columnAlignment = ParseAlignment(col);
                    if (columnAlignment == null) {
                        columnAlignment = groupAlignment;
                    }

                    columnIndex = CaptureSpannedColumnAlignment(alignments, columnIndex, col, columnAlignment, replaceExisting: false, maxExpandedColumns: maxExpandedColumns);
                }

                continue;
            }

            if (HasEffectiveTagName(child, context, "COL")) {
                columnIndex = CaptureSpannedColumnAlignment(alignments, columnIndex, child, ParseAlignment(child), replaceExisting: false, maxExpandedColumns: maxExpandedColumns);
            }
        }
    }

    private static int CaptureSpannedColumnAlignment(List<OfficeAlignment?> alignments, int columnIndex, IElement columnElement, OfficeAlignment? alignment, bool replaceExisting, int maxExpandedColumns) {
        int span = ParseColumnSpan(columnElement.GetAttribute("span"));
        return CaptureSpannedColumnAlignment(alignments, columnIndex, span, alignment, replaceExisting, maxExpandedColumns: maxExpandedColumns);
    }

    private static int CaptureSpannedColumnAlignment(List<OfficeAlignment?> alignments, int columnIndex, int span, OfficeAlignment? alignment, bool replaceExisting, int maxExpandedColumns) {
        int boundedSpan = Math.Min(span, Math.Max(0, maxExpandedColumns - columnIndex));
        for (int offset = 0; offset < boundedSpan; offset++) {
            CaptureColumnAlignment(alignments, columnIndex + offset, alignment, replaceExisting);
        }

        return columnIndex + boundedSpan;
    }

    private static void CaptureColumnGroupWidths(IElement table, ConversionContext context, List<double?> widthPoints, List<double?> widthWeights, int maxExpandedColumns) {
        int columnIndex = 0;
        foreach (var child in table.Children) {
            if (HasEffectiveTagName(child, context, "COLGROUP")) {
                var colElements = child.Children
                    .Where(col => HasEffectiveTagName(col, context, "COL"))
                    .ToList();
                ColumnWidthHint groupWidth = ParseColumnWidth(child);
                if (colElements.Count == 0) {
                    columnIndex = CaptureSpannedColumnWidth(widthPoints, widthWeights, columnIndex, child, groupWidth, replaceExisting: false, maxExpandedColumns: maxExpandedColumns);
                    continue;
                }

                foreach (var col in colElements) {
                    ColumnWidthHint columnWidth = ParseColumnWidth(col);
                    if (!columnWidth.HasValue) {
                        columnWidth = groupWidth;
                    }

                    columnIndex = CaptureSpannedColumnWidth(widthPoints, widthWeights, columnIndex, col, columnWidth, replaceExisting: false, maxExpandedColumns: maxExpandedColumns);
                }

                continue;
            }

            if (HasEffectiveTagName(child, context, "COL")) {
                columnIndex = CaptureSpannedColumnWidth(widthPoints, widthWeights, columnIndex, child, ParseColumnWidth(child), replaceExisting: false, maxExpandedColumns: maxExpandedColumns);
            }
        }
    }

    private static int CaptureSpannedColumnWidth(List<double?> widthPoints, List<double?> widthWeights, int columnIndex, IElement columnElement, ColumnWidthHint width, bool replaceExisting, int maxExpandedColumns) {
        int span = ParseColumnSpan(columnElement.GetAttribute("span"));
        return CaptureSpannedColumnWidth(widthPoints, widthWeights, columnIndex, span, width, replaceExisting, maxExpandedColumns: maxExpandedColumns);
    }

    private static int CaptureSpannedColumnWidth(List<double?> widthPoints, List<double?> widthWeights, int columnIndex, int span, ColumnWidthHint width, bool replaceExisting, int maxExpandedColumns) {
        int boundedSpan = Math.Min(span, Math.Max(0, maxExpandedColumns - columnIndex));
        for (int offset = 0; offset < boundedSpan; offset++) {
            CaptureColumnWidth(widthPoints, widthWeights, columnIndex + offset, width, replaceExisting);
        }

        return columnIndex + boundedSpan;
    }

    private static void CaptureColumnWidth(List<double?> widthPoints, List<double?> widthWeights, int columnIndex, ColumnWidthHint width, bool replaceExisting) {
        if (!width.HasValue) {
            return;
        }

        while (widthPoints.Count <= columnIndex) {
            widthPoints.Add(null);
        }

        while (widthWeights.Count <= columnIndex) {
            widthWeights.Add(null);
        }

        if (!replaceExisting && (widthPoints[columnIndex].HasValue || widthWeights[columnIndex].HasValue)) {
            return;
        }

        widthPoints[columnIndex] = width.Points;
        widthWeights[columnIndex] = width.Weight;
    }

    private static int ParseColumnSpan(string? rawSpan) {
        if (!HtmlIntegerSemantics.TryParsePositiveInteger(rawSpan, out int span)) {
            return 1;
        }

        return Math.Min(span, 512);
    }

    private static int ParseCellSpan(string? rawSpan) {
        if (!HtmlIntegerSemantics.TryParsePositiveInteger(rawSpan, out int span)) {
            return 1;
        }

        return Math.Min(span, 512);
    }

    private static void UpdateActiveCellRowSpans(List<int> activeRowSpans, int logicalColumn, int columnSpan, int rowSpan) {
        if (rowSpan <= 1) {
            return;
        }

        int span = Math.Max(1, columnSpan);
        while (activeRowSpans.Count < logicalColumn + span) {
            activeRowSpans.Add(0);
        }

        for (int offset = 0; offset < span; offset++) {
            int column = logicalColumn + offset;
            activeRowSpans[column] = Math.Max(activeRowSpans[column], rowSpan);
        }
    }

    private static void DecrementActiveCellRowSpans(List<int> activeRowSpans) {
        for (int column = 0; column < activeRowSpans.Count; column++) {
            if (activeRowSpans[column] > 0) {
                activeRowSpans[column]--;
            }
        }
    }

    private static void ApplyColumnWidths(TableBlock table, List<double?> widthPoints, List<double?> widthWeights) {
        int columnCount = table.Headers.Count;
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
            columnCount = Math.Max(columnCount, table.Rows[rowIndex].Count);
        }

        bool hasFixedWidths = false;
        table.ColumnWidthList.Clear();
        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            double? width = columnIndex < widthPoints.Count ? widthPoints[columnIndex] : null;
            table.ColumnWidthList.Add(width.HasValue ? OfficeLength.Points(width.Value) : null);
            hasFixedWidths |= width.HasValue;
        }

        if (!hasFixedWidths) {
            table.ColumnWidthList.Clear();
        }

        bool hasWeights = false;
        table.ColumnWidthWeightList.Clear();
        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            double weight = columnIndex < widthWeights.Count && widthWeights[columnIndex].HasValue
                ? widthWeights[columnIndex]!.Value
                : 1D;
            table.ColumnWidthWeightList.Add(weight);
            if (Math.Abs(weight - 1D) > 0.001) {
                hasWeights = true;
            }
        }

        if (!hasWeights) {
            table.ColumnWidthWeightList.Clear();
        }
    }

    private static void ApplyColumnAlignments(TableBlock table, List<OfficeAlignment?> alignments) {
        int columnCount = table.Headers.Count;
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
            columnCount = Math.Max(columnCount, table.Rows[rowIndex].Count);
        }

        table.AlignmentList.Clear();
        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            table.AlignmentList.Add(columnIndex < alignments.Count ? alignments[columnIndex] : null);
        }
    }

    private static IEnumerable<IElement> EnumerateTableRows(IElement table, ConversionContext context) {
        foreach (var child in table.Children) {
            if (HasEffectiveTagName(child, context, "TR")) {
                yield return child;
                continue;
            }

            if (!HasEffectiveTagName(child, context, "THEAD")
                && !HasEffectiveTagName(child, context, "TBODY")
                && !HasEffectiveTagName(child, context, "TFOOT")) {
                continue;
            }

            foreach (var row in child.Children) {
                if (HasEffectiveTagName(row, context, "TR")) {
                    yield return row;
                }
            }
        }
    }

    private static OfficeAlignment? ParseAlignment(IElement cell) {
        if (cell.Attributes.Length == 0) {
            return null;
        }

        var alignment = ParseAlignmentValue(cell.GetLowerCaseNamedAttribute("align"));
        if (alignment != null) {
            return alignment;
        }

        alignment = ParseAlignmentValue(TryGetStyleDeclarationValue(cell.GetLowerCaseNamedAttribute("style"), "text-align"));
        if (alignment != null) {
            return alignment;
        }

        return ParseAlignmentClassTokens(cell.GetLowerCaseNamedAttribute("class"));
    }

    private static ColumnWidthHint ParseColumnWidth(IElement element) {
        if (element.Attributes.Length == 0) {
            return ColumnWidthHint.None;
        }

        ColumnWidthHint width = ParseColumnWidthValue(element.GetLowerCaseNamedAttribute("width"));
        if (width.HasValue) {
            return width;
        }

        return ParseColumnWidthValue(TryGetStyleDeclarationValue(element.GetLowerCaseNamedAttribute("style"), "width"));
    }

    private static string? ParseBackgroundColor(string? style) {
        string? color = NormalizeCssColor(TryGetStyleDeclarationValue(style, "background-color"));
        if (color != null) {
            return color;
        }

        return NormalizeCssBackgroundColor(TryGetStyleDeclarationValue(style, "background"));
    }

    private static OfficeColor? ToOfficeColor(string? cssColor) =>
        OfficeColor.TryParse(cssColor, OfficeColorSyntax.Css, out OfficeColor color) ? color : null;

    private static string? ParseTextColor(string? style) {
        return NormalizeCssColor(TryGetStyleDeclarationValue(style, "color"));
    }

    private static bool ParseFontWeightBold(string? style) {
        string? value = TryGetStyleDeclarationValue(style, "font-weight");
        if (string.IsNullOrWhiteSpace(value)) {
            return false;
        }

        string fontWeight = value!.Trim();
        int importantIndex = fontWeight.IndexOf("!important", StringComparison.OrdinalIgnoreCase);
        if (importantIndex >= 0) {
            fontWeight = fontWeight.Substring(0, importantIndex).Trim();
        }

        if (fontWeight.Equals("bold", StringComparison.OrdinalIgnoreCase) || fontWeight.Equals("bolder", StringComparison.OrdinalIgnoreCase)) {
            return true;
        }

        return int.TryParse(fontWeight, NumberStyles.Integer, CultureInfo.InvariantCulture, out int numericWeight) && numericWeight >= 600;
    }

    private static bool ParseFontStyleItalic(string? style) {
        string? value = TryGetStyleDeclarationValue(style, "font-style");
        if (string.IsNullOrWhiteSpace(value)) {
            return false;
        }

        string fontStyle = value!.Trim();
        int importantIndex = fontStyle.IndexOf("!important", StringComparison.OrdinalIgnoreCase);
        if (importantIndex >= 0) {
            fontStyle = fontStyle.Substring(0, importantIndex).Trim();
        }

        return fontStyle.Equals("italic", StringComparison.OrdinalIgnoreCase) || fontStyle.Equals("oblique", StringComparison.OrdinalIgnoreCase);
    }

    private static bool ParseTextDecoration(string? style, string decoration) {
        string? value = TryGetStyleDeclarationValue(style, "text-decoration");
        if (string.IsNullOrWhiteSpace(value)) {
            return false;
        }

        string textDecoration = value!.Trim();
        int importantIndex = textDecoration.IndexOf("!important", StringComparison.OrdinalIgnoreCase);
        if (importantIndex >= 0) {
            textDecoration = textDecoration.Substring(0, importantIndex).Trim();
        }

        return textDecoration.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
            .Any(token => token.Equals(decoration, StringComparison.OrdinalIgnoreCase));
    }

    private static string? NormalizeCssBackgroundColor(string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return null;
        }

        string candidate = value!.Trim();
        if (candidate.StartsWith("rgb(", StringComparison.OrdinalIgnoreCase) || candidate.StartsWith("rgba(", StringComparison.OrdinalIgnoreCase)) {
            int end = candidate.IndexOf(')');
            return end > 0 ? NormalizeCssColor(candidate.Substring(0, end + 1)) : null;
        }

        int separator = candidate.IndexOfAny(new[] { ' ', '\t', '\r', '\n' });
        if (separator > 0) {
            candidate = candidate.Substring(0, separator);
        }

        return NormalizeCssColor(candidate);
    }

    private static string? NormalizeCssColor(string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return null;
        }

        string color = value!.Trim();
        int importantIndex = color.IndexOf("!important", StringComparison.OrdinalIgnoreCase);
        if (importantIndex >= 0) {
            color = color.Substring(0, importantIndex).Trim();
        }

        if (color.Equals("transparent", StringComparison.OrdinalIgnoreCase)) {
            return null;
        }

        if (TryNormalizeRgbColor(color, out string? normalizedRgb)) {
            return normalizedRgb;
        }

        if (color.StartsWith("#", StringComparison.Ordinal) && (color.Length == 4 || color.Length == 5 || color.Length == 7 || color.Length == 9)) {
            return color.ToLowerInvariant();
        }

        if (color.All(static c => char.IsLetter(c))) {
            return color;
        }

        return null;
    }

    private static bool TryNormalizeRgbColor(string color, out string? normalized) {
        normalized = null;
        bool rgba = color.StartsWith("rgba(", StringComparison.OrdinalIgnoreCase);
        if (!rgba && !color.StartsWith("rgb(", StringComparison.OrdinalIgnoreCase)) {
            return false;
        }

        int start = color.IndexOf('(');
        int end = color.LastIndexOf(')');
        if (start < 0 || end <= start) {
            return false;
        }

        string[] parts = color.Substring(start + 1, end - start - 1).Split(',');
        if ((!rgba && parts.Length != 3) || (rgba && parts.Length != 4)) {
            return false;
        }

        if (!TryParseCssByte(parts[0], out byte r) ||
            !TryParseCssByte(parts[1], out byte g) ||
            !TryParseCssByte(parts[2], out byte b)) {
            return false;
        }

        if (rgba && TryParseCssAlpha(parts[3], out double alpha) && alpha <= 0D) {
            return true;
        }

        normalized = "#" + r.ToString("x2", CultureInfo.InvariantCulture) + g.ToString("x2", CultureInfo.InvariantCulture) + b.ToString("x2", CultureInfo.InvariantCulture);
        return true;
    }

    private static bool TryParseCssByte(string value, out byte result) {
        result = 0;
        string trimmed = value.Trim();
        if (trimmed.EndsWith("%", StringComparison.Ordinal)) {
            string percentText = trimmed.Substring(0, trimmed.Length - 1).Trim();
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(percentText, NumberStyles.Float, CultureInfo.InvariantCulture, out double percent)) {
                return false;
            }

            result = ClampCssByte(percent * 255D / 100D);
            return true;
        }

        if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) {
            return false;
        }

        result = ClampCssByte(number);
        return true;
    }

    private static bool TryParseCssAlpha(string value, out double result) {
        string trimmed = value.Trim();
        if (trimmed.EndsWith("%", StringComparison.Ordinal)) {
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(trimmed.Substring(0, trimmed.Length - 1).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out result)) {
                return false;
            }

            result /= 100D;
            return true;
        }

        return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out result);
    }

    private static byte ClampCssByte(double value) {
        if (value <= 0D || double.IsNaN(value)) {
            return 0;
        }

        if (value >= 255D || double.IsInfinity(value)) {
            return 255;
        }

        return (byte)Math.Round(value);
    }

    private static ColumnWidthHint ParseColumnWidthValue(string? rawWidth) {
        if (string.IsNullOrWhiteSpace(rawWidth)) {
            return ColumnWidthHint.None;
        }

        string value = rawWidth!.Trim();
        int importantIndex = value.IndexOf("!important", StringComparison.OrdinalIgnoreCase);
        if (importantIndex >= 0) {
            value = value.Substring(0, importantIndex).Trim();
        }

        if (value.EndsWith("%", StringComparison.Ordinal)) {
            string numeric = value.Substring(0, value.Length - 1).Trim();
            if (TryParsePositiveFiniteDouble(numeric, out double percentage)) {
                return ColumnWidthHint.FromWeight(percentage);
            }
        }

        string unit = string.Empty;
        int unitStart = value.Length;
        while (unitStart > 0 && (char.IsLetter(value[unitStart - 1]) || value[unitStart - 1] == '%')) {
            unitStart--;
        }

        if (unitStart < value.Length) {
            unit = value.Substring(unitStart).Trim().ToLowerInvariant();
            value = value.Substring(0, unitStart).Trim();
        }

        if (!TryParsePositiveFiniteDouble(value, out double numericValue)) {
            return ColumnWidthHint.None;
        }

        switch (unit) {
            case "":
            case "px":
                return ColumnWidthHint.FromPoints(numericValue * 0.75D);
            case "pt":
                return ColumnWidthHint.FromPoints(numericValue);
            case "in":
                return ColumnWidthHint.FromPoints(numericValue * 72D);
            case "cm":
                return ColumnWidthHint.FromPoints(numericValue * 72D / 2.54D);
            case "mm":
                return ColumnWidthHint.FromPoints(numericValue * 72D / 25.4D);
            case "pc":
                return ColumnWidthHint.FromPoints(numericValue * 12D);
            default:
                return ColumnWidthHint.None;
        }
    }

    private static bool TryParsePositiveFiniteDouble(string value, out double result) {
        if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out result)
            && result > 0D
            && !double.IsNaN(result)
            && !double.IsInfinity(result)) {
            return true;
        }

        result = 0D;
        return false;
    }

    private static OfficeAlignment? ParseAlignmentValue(string? rawAlignment) {
        if (string.IsNullOrWhiteSpace(rawAlignment)) {
            return null;
        }

        switch (rawAlignment!.Trim().ToLowerInvariant()) {
            case "left":
                return OfficeAlignment.Left;
            case "center":
                return OfficeAlignment.Center;
            case "right":
                return OfficeAlignment.Right;
            default:
                return null;
        }
    }

    private static OfficeAlignment? ParseAlignmentClassTokens(string? classValue) {
        if (string.IsNullOrWhiteSpace(classValue)) {
            return null;
        }

        foreach (string rawToken in classValue!.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)) {
            string token = rawToken.Trim().Replace('_', '-').ToLowerInvariant();
            switch (token) {
                case "left":
                case "align-left":
                case "alignleft":
                case "left-align":
                case "text-left":
                case "ta-left":
                case "has-text-left":
                case "is-left":
                    return OfficeAlignment.Left;
                case "center":
                case "align-center":
                case "aligncenter":
                case "center-align":
                case "text-center":
                case "ta-center":
                case "has-text-center":
                case "has-text-centered":
                case "is-center":
                case "is-centered":
                    return OfficeAlignment.Center;
                case "right":
                case "align-right":
                case "alignright":
                case "right-align":
                case "text-right":
                case "ta-right":
                case "has-text-right":
                case "is-right":
                    return OfficeAlignment.Right;
            }
        }

        return null;
    }

    private static TableCell CreateTableCell(IElement cell, ConversionContext context) {
        if (HasDirectBlockChildren(cell, context)) {
            return new TableCell(ConvertNodesToBlocks(cell.ChildNodes, context));
        }

        var inlineSequence = NormalizeInlineSequenceForBlock(ConvertInlineNodesToInlineSequence(cell.ChildNodes, context));
        if (!HasVisibleInlineContent(inlineSequence)) {
            return new TableCell();
        }

        return new TableCell(new ParagraphBlock(inlineSequence));
    }

    private static string RenderTableCellToMarkdown(TableCell cell) {
        if (cell == null || cell.ChildBlocks.Count == 0) {
            return string.Empty;
        }

        return cell.Markdown.Replace("  \n", "<br>");
    }

    private sealed class ColumnWidthHint {
        private ColumnWidthHint(double? points, double? weight) {
            Points = points;
            Weight = weight;
        }

        public static ColumnWidthHint None { get; } = new ColumnWidthHint(null, null);

        public double? Points { get; }

        public double? Weight { get; }

        public bool HasValue => Points.HasValue || Weight.HasValue;

        public static ColumnWidthHint FromPoints(double points) => new ColumnWidthHint(points, null);

        public static ColumnWidthHint FromWeight(double weight) => new ColumnWidthHint(null, weight);
    }

}
