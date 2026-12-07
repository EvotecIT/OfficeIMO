namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    private static bool LooksLikeCompactHeaderRow(PdfStructuredTable table) {
        if (table.Rows.Count == 0 || !LooksLikeHeaderRow(table.Rows[0])) return false;
        double occupiedWidthInFontSizes = 0D;
        for (int columnIndex = 0; columnIndex < table.Rows[0].Length; columnIndex++) {
            string value = ContentStructureExtractor.NormalizeShattered(table.Rows[0][columnIndex]).Trim();
            if (ContentStructureExtractor.EndsWithSentenceTerminal(value) ||
                !TryGetOccupiedCellWidthInFontSizes(
                    table,
                    rowIndex: 0,
                    columnIndex,
                    out double compactness) ||
                compactness > MaximumCompactCellWidthInFontSizes) return false;
            occupiedWidthInFontSizes += compactness;
        }
        return occupiedWidthInFontSizes <=
               table.Rows[0].Length * MaximumAverageCompactCellWidthInFontSizes * 4D / 3D;
    }

    private static bool HasValidatedRows(PdfStructuredTable table, IReadOnlyList<TextLayoutEngine.TextLine> sourceLines) {
        int columnCount = table.Columns.Count;
        if (columnCount < 2 || table.Rows.Count < 2) return false;
        if (HasHangingListColumnEvidence(table)) return false;

        int denseRows = 0;
        bool hasTabularValueEvidence = false;
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
            string[] row = table.Rows[rowIndex];
            int populatedCells = 0;
            for (int columnIndex = 0; columnIndex < Math.Min(columnCount, row.Length); columnIndex++) {
                string value = row[columnIndex];
                if (!string.IsNullOrWhiteSpace(value)) populatedCells++;
                if (rowIndex > 0 && IsTabularValue(value)) hasTabularValueEvidence = true;
            }
            if (populatedCells >= 2 && populatedCells * 2 >= columnCount) denseRows++;
        }

        bool dense = denseRows >= 2 && denseRows * 2 >= table.Rows.Count;
        bool emphasizedHeader = HasEmphasizedHeader(sourceLines);
        if (HasNarrativeColumnEvidence(table)) return false;
        bool compactGrid = HasCompactCellGrid(table) && !HasPageColumnLikeGutters(sourceLines);
        return LooksLikeSparseFormGrid(table) ||
               (dense && (
                   hasTabularValueEvidence ||
                   emphasizedHeader ||
                   compactGrid ||
                   HasStableColumnAnchors(table, sourceLines)));
    }

    /// <summary>Aligned list markers are not a header column, even when the first item is emphasized.</summary>
    private static bool HasHangingListColumnEvidence(PdfStructuredTable table) {
        if (table.Rows.Count < 2 || table.Rows[0].Length < 2) return false;
        // Parse the isolated cell through the same grammar as the composed row.
        // Numbered markers normalize their closing punctuation in that grammar.
        const string placeholder = "\uFFFC";
        string firstCell = ContentStructureExtractor.NormalizeShattered(table.Rows[0][0]).Trim();
        if (!ContentStructureExtractor.TryParseListItemText(firstCell + " " + placeholder,
                out string marker, out string body, out _) || body != placeholder ||
            !ContentStructureExtractor.TryParseListItemText(string.Join(" ", table.Rows[0]),
                out string rowMarker, out _, out _) || marker != rowMarker) return false;
        int listRows = table.Rows.Count(row =>
            ContentStructureExtractor.TryParseListItemText(string.Join(" ", row), out _, out _, out _));
        return listRows >= 2 && listRows * 2 >= table.Rows.Count;
    }

    private static bool HasNarrativeColumnEvidence(PdfStructuredTable table) {
        if (table.Columns.Count < 2 || table.SourceRuns.Count < 2) return false;
        bool columnMajor = HasColumnMajorSourceOrder(table);
        int sentenceCells = table.Rows.Sum(row => row.Count(value =>
            ContentStructureExtractor.EndsWithSentenceTerminal(value.Trim())));
        bool wrappedProse = table.Rows.Count >= 3 && sentenceCells >= table.Columns.Count - 1 &&
            !table.Rows[0].All(static value => value.Count(static character => character == ' ') < 2) &&
            table.Rows.SelectMany(static row => row)
                .Count(static value => value.Count(static character => character == ' ') >= 2) * 2 >=
            table.Rows.Sum(static row => row.Count(static value => !string.IsNullOrWhiteSpace(value))) &&
            columnMajor;
        if (!wrappedProse && (table.Columns.Count != 2 || sentenceCells < table.Rows.Count)) return false;
        double[] baselines = table.SourceRuns.Select(static run => run.Y).Distinct().OrderBy(static value => value).ToArray();
        double fontSize = table.SourceRuns.Select(static span => span.FontSize).DefaultIfEmpty(1D).Max();
        if (table.SourceRuns.Where(run => Math.Abs(run.Y - baselines[baselines.Length - 1]) <= 2D)
            .Where(static run => !string.IsNullOrWhiteSpace(run.Text)).All(static run => run.IsBold)) return false;
        bool widelySpaced = baselines.Length >= 2 && baselines.Zip(baselines.Skip(1), static (lower, upper) => upper - lower)
            .All(gap => gap > fontSize * 2.2D);
        // Aligned prose columns can have normal paragraph spacing. Width provides
        // independent evidence when the cells are much longer than a compact grid.
        double occupiedWidth = table.SourceRuns.Where(static run => !string.IsNullOrWhiteSpace(run.Text))
            .Sum(static run => Math.Max(0D, run.Advance));
        int populatedCells = table.Rows.Sum(static row => row.Count(static value => !string.IsNullOrWhiteSpace(value)));
        return wrappedProse || widelySpaced || (fontSize > 0D && populatedCells > 0 &&
            occupiedWidth > populatedCells * fontSize * MaximumAverageCompactCellWidthInFontSizes &&
            !(LooksLikeCompactHeaderRow(table) && HasRowMajorSourceOrder(table)));
    }

    // Width alone cannot turn a compact labelled table into prose when every
    // painted run belongs unambiguously to a cell and rows are painted in order.
    private static bool HasRowMajorSourceOrder(PdfStructuredTable table) {
        if (table.SourceLines.Count != table.Rows.Count || table.SourceRuns.Count == 0) return false;
        var cells = new Dictionary<PdfTextSpan, (int Row, int Column)>();
        for (int row = 0; row < table.SourceLines.Count; row++) {
            foreach (PdfTextSpan run in table.SourceLines[row].Spans) {
                if (string.IsNullOrWhiteSpace(run.Text)) continue;
                if (run.ContentOrderKey is null) return false;
                double center = run.X + Math.Max(0D, run.Advance) / 2D;
                int column = -1;
                for (int index = 0; index < table.Columns.Count; index++) {
                    PdfStructuredTableColumn bounds = table.Columns[index];
                    if (center < Math.Min(bounds.From, bounds.To) || center > Math.Max(bounds.From, bounds.To)) continue;
                    if (column >= 0) return false;
                    column = index;
                }
                if (column < 0 || cells.ContainsKey(run)) return false;
                cells.Add(run, (row, column));
            }
        }
        int previousRow = -1;
        var covered = new HashSet<(int Row, int Column)>();
        foreach (PdfTextSpan run in table.SourceRuns.OrderBy(static run => run.ContentOrderKey)) {
            if (string.IsNullOrWhiteSpace(run.Text)) continue;
            if (!cells.TryGetValue(run, out var cell) || cell.Row < previousRow) return false;
            covered.Add(cell);
            previousRow = cell.Row;
        }
        return covered.Count == table.Rows.Count * table.Columns.Count;
    }

    // Paragraph columns are painted down one column before the next. Row-major
    // table cells can contain the same prose and must retain their table identity.
    private static bool HasColumnMajorSourceOrder(PdfStructuredTable table) {
        if (table.SourceRuns.Any(static run => run.ContentOrderKey is null)) return false;
        var seen = new bool[table.Columns.Count];
        int previous = -1, count = 0;
        foreach (PdfTextSpan run in table.SourceRuns.OrderBy(static run => run.ContentOrderKey)) {
            if (string.IsNullOrWhiteSpace(run.Text)) continue;
            double center = run.X + Math.Max(0D, run.Advance) / 2D;
            int column = table.MutableColumns.FindIndex(value => center >= value.From && center <= value.To);
            if (column < 0) return false;
            if (column == previous) continue;
            if (seen[column]) return false;
            seen[column] = true;
            count++;
            previous = column;
        }
        return count == table.Columns.Count;
    }

    private static bool LooksLikeSparseFormGrid(PdfStructuredTable table) {
        if (table.Rows.Count < 3 ||
            !LooksLikeCompactHeaderRow(table)) return false;

        var sparseRowsByColumn = new int[table.Columns.Count];
        for (int rowIndex = 1; rowIndex < table.Rows.Count; rowIndex++) {
            string[] row = table.Rows[rowIndex];
            int populatedCells = 0;
            int populatedColumn = -1;
            for (int columnIndex = 0; columnIndex < Math.Min(row.Length, table.Columns.Count); columnIndex++) {
                if (string.IsNullOrWhiteSpace(row[columnIndex])) continue;
                populatedCells++;
                populatedColumn = columnIndex;
            }
            if (populatedCells != 1 || populatedColumn < 0) continue;

            string label = ContentStructureExtractor.NormalizeShattered(row[populatedColumn]).Trim();
            if (label.Length > 0 &&
                TryGetOccupiedCellWidthInFontSizes(
                    table,
                    rowIndex,
                    populatedColumn,
                    out double compactness) &&
                compactness <= MaximumCompactCellWidthInFontSizes * 1.25D &&
                !ContentStructureExtractor.EndsWithSentenceTerminal(label)) {
                sparseRowsByColumn[populatedColumn]++;
            }
        }
        return sparseRowsByColumn.Any(static count => count >= 2);
    }

    private static bool HasPageColumnLikeGutters(IReadOnlyList<TextLayoutEngine.TextLine> sourceLines) {
        if (sourceLines.Count < 3) return false;

        int separatedLines = 0;
        int inspectedLines = 0;
        double[]? occupiedWidths = null;
        try {
            for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) {
                PdfTextSpan[] spans = sourceLines[lineIndex].VisibleSpansByX;
                if (spans.Length < 2) continue;

                inspectedLines++;
                double largestGap = 0D;
                if (occupiedWidths == null || occupiedWidths.Length < spans.Length) {
                    if (occupiedWidths != null) System.Buffers.ArrayPool<double>.Shared.Return(occupiedWidths);
                    occupiedWidths = System.Buffers.ArrayPool<double>.Shared.Rent(spans.Length);
                }
                for (int spanIndex = 0; spanIndex < spans.Length; spanIndex++) {
                    occupiedWidths[spanIndex] = Math.Max(1D, spans[spanIndex].Advance);
                    if (spanIndex > 0) {
                        double previousRight = spans[spanIndex - 1].X + Math.Max(0D, spans[spanIndex - 1].Advance);
                        largestGap = Math.Max(largestGap, spans[spanIndex].X - previousRight);
                    }
                }
                Array.Sort(occupiedWidths, 0, spans.Length);
                double medianOccupiedWidth = occupiedWidths[spans.Length / 2];
                if (largestGap > Math.Max(72D, medianOccupiedWidth)) separatedLines++;
            }
        } finally {
            if (occupiedWidths != null) System.Buffers.ArrayPool<double>.Shared.Return(occupiedWidths);
        }

        return inspectedLines >= 3 && separatedLines * 4 >= inspectedLines * 3;
    }

    private static double GetOccupiedWidthInFontSizes(TextLayoutEngine.TextLine line) {
        double left = double.MaxValue;
        double right = double.MinValue;
        double fontSize = 0D;
        for (int spanIndex = 0; spanIndex < line.Spans.Count; spanIndex++) {
            PdfTextSpan span = line.Spans[spanIndex];
            if (string.IsNullOrWhiteSpace(span.Text)) continue;
            double spanEnd = span.X + span.Advance;
            left = Math.Min(left, Math.Min(span.X, spanEnd));
            right = Math.Max(right, Math.Max(span.X, spanEnd));
            fontSize = Math.Max(fontSize, span.FontSize);
        }
        return fontSize > 0D && right >= left
            ? (right - left) / fontSize
            : double.PositiveInfinity;
    }

    private static bool TryGetOccupiedCellWidthInFontSizes(
        PdfStructuredTable table,
        int rowIndex,
        int columnIndex,
        out double compactness) {
        compactness = double.PositiveInfinity;
        if (table.SourceLines.Count != table.Rows.Count ||
            rowIndex < 0 || rowIndex >= table.SourceLines.Count ||
            columnIndex < 0 || columnIndex >= table.Columns.Count) return false;

        PdfStructuredTableColumn column = table.Columns[columnIndex];
        double columnLeft = Math.Min(column.From, column.To) - 0.5D;
        double columnRight = Math.Max(column.From, column.To) + 0.5D;
        TextLayoutEngine.TextLine line = table.SourceLines[rowIndex];
        double left = double.MaxValue;
        double right = double.MinValue;
        double fontSize = 0D;
        for (int spanIndex = 0; spanIndex < line.Spans.Count; spanIndex++) {
            PdfTextSpan span = line.Spans[spanIndex];
            if (string.IsNullOrWhiteSpace(span.Text) ||
                span.X < columnLeft || span.X > columnRight) continue;
            double spanEnd = span.X + span.Advance;
            left = Math.Min(left, Math.Min(span.X, spanEnd));
            right = Math.Max(right, Math.Max(span.X, spanEnd));
            fontSize = Math.Max(fontSize, span.FontSize);
        }
        if (fontSize <= 0D || right < left) return false;
        compactness = (right - left) / fontSize;
        return true;
    }

    private static bool HasStrongTwoRowEvidence(
        PdfStructuredTable table,
        List<TextLayoutEngine.TextLine> sourceLines) {
        if (table.Rows.Count != 2 || sourceLines.Count != 2) return false;
        return HasStrongHeaderAndBodyEvidence(table, sourceLines);
    }

    private static bool HasStrongHeaderAndBodyEvidence(
        PdfStructuredTable table,
        List<TextLayoutEngine.TextLine> sourceLines) {
        if (table.Rows.Count < 2 || sourceLines.Count < 2) return false;
        if (!LooksLikeHeaderRow(table.Rows[0])) return false;
        return table.Rows.Skip(1).Any(static row => row.Any(IsTabularValue)) ||
               (HasStableColumnAnchors(table, sourceLines) && HasEmphasizedHeader(sourceLines));
    }

    private static bool HasCompactCellGrid(PdfStructuredTable table) {
        if (table.Rows.Count < 2 || !LooksLikeHeaderRow(table.Rows[0])) return false;
        int populatedCells = 0;
        double occupiedWidthInFontSizes = 0D;
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
            string[] row = table.Rows[rowIndex];
            if (row.Length < table.Columns.Count) return false;
            for (int columnIndex = 0; columnIndex < table.Columns.Count; columnIndex++) {
                string value = row[columnIndex].Trim();
                if (value.Length == 0) return false;
                if (!TryGetOccupiedCellWidthInFontSizes(
                        table,
                        rowIndex,
                        columnIndex,
                        out double compactness) ||
                    compactness > MaximumCompactCellWidthInFontSizes) return false;
                populatedCells++;
                occupiedWidthInFontSizes += compactness;
            }
        }
        return populatedCells > 0 &&
               occupiedWidthInFontSizes <= populatedCells * MaximumAverageCompactCellWidthInFontSizes;
    }

    private static bool HasStableColumnAnchors(
        PdfStructuredTable table,
        IReadOnlyList<TextLayoutEngine.TextLine> sourceLines) {
        if (table.Rows.Count < 2 || !LooksLikeHeaderRow(table.Rows[0])) return false;
        for (int columnIndex = 0; columnIndex < table.Columns.Count; columnIndex++) {
            PdfStructuredTableColumn column = table.Columns[columnIndex];
            double left = Math.Min(column.From, column.To) - 0.5D;
            double right = Math.Max(column.From, column.To) + 0.5D;
            var leftAnchors = new List<double>();
            var centerAnchors = new List<double>();
            var rightAnchors = new List<double>();
            var fontSizes = new List<double>();
            for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) {
                PdfTextSpan[] cellSpans = sourceLines[lineIndex].Spans
                    .Where(span => span.X >= left && span.X <= right && !string.IsNullOrWhiteSpace(span.Text))
                    .ToArray();
                if (cellSpans.Length == 0) continue;
                double cellLeft = cellSpans.Min(static span => span.X);
                double cellRight = cellSpans.Max(static span => span.X + Math.Max(0D, span.Advance));
                leftAnchors.Add(cellLeft);
                centerAnchors.Add((cellLeft + cellRight) / 2D);
                rightAnchors.Add(cellRight);
                fontSizes.Add(cellSpans.Max(static span => span.FontSize));
            }
            if (leftAnchors.Count < 2) return false;
            double tolerance = Math.Max(8D, Median(fontSizes));
            if (!HasStableAnchor(leftAnchors, tolerance) &&
                !HasStableAnchor(centerAnchors, tolerance) &&
                !HasStableAnchor(rightAnchors, tolerance)) return false;
        }
        return true;
    }

    private static bool HasStableAnchor(List<double> anchors, double tolerance) =>
        anchors.Max() - anchors.Min() <= tolerance;

    private static bool HasEmphasizedHeader(IReadOnlyList<TextLayoutEngine.TextLine> sourceLines) {
        if (sourceLines.Count < 2) return false;
        double headerY = sourceLines.Max(static line => line.Y);
        PdfTextSpan[] headerSpans = sourceLines
            .Where(line => Math.Abs(line.Y - headerY) <= 2D)
            .SelectMany(static line => line.Spans)
            .Where(static span => !string.IsNullOrWhiteSpace(span.Text))
            .ToArray();
        return headerSpans.Length >= 2 && headerSpans.All(static span => span.IsBold);
    }

    internal static bool HasDistinctEmphasizedHeader(IReadOnlyList<PdfUnderstandingLine> sourceLines) {
        if (sourceLines.Count < 2) return false;
        var baselines = new PdfDoubleAggregate();
        for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) baselines.Add(sourceLines[lineIndex].BaselineY);
        double headerY = baselines.Maximum;
        // The header needs two different visible runs, all bold; the body needs a visible run that is not bold.
        PdfTextSpan? firstHeaderSpan = null;
        bool hasSecondHeaderSpan = false;
        bool headerAllBold = true;
        bool hasBodySpan = false;
        bool bodyHasRegularSpan = false;
        for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) {
            PdfUnderstandingLine line = sourceLines[lineIndex];
            bool header = Math.Abs(line.BaselineY - headerY) <= 2D;
            bool body = line.BaselineY < headerY - 2D;
            if (!header && !body) continue;
            for (int wordIndex = 0; wordIndex < line.Words.Count; wordIndex++) {
                IReadOnlyList<PdfTextSpan> runs = line.Words[wordIndex].SourceRuns;
                for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                    PdfTextSpan span = runs[runIndex];
                    if (string.IsNullOrWhiteSpace(span.Text)) continue;
                    if (header) {
                        if (firstHeaderSpan is null) firstHeaderSpan = span;
                        else if (!ReferenceEquals(firstHeaderSpan, span)) hasSecondHeaderSpan = true;
                        if (!span.IsBold) headerAllBold = false;
                    } else {
                        hasBodySpan = true;
                        if (!span.IsBold) bodyHasRegularSpan = true;
                    }
                }
            }
        }
        return hasSecondHeaderSpan &&
               hasBodySpan &&
               headerAllBold &&
               bodyHasRegularSpan;
    }

    private static bool IsTabularValue(string value) => HasManyDigits(value);

}
