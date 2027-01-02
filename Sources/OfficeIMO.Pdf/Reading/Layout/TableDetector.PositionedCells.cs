namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    internal static List<PdfStructuredTable> DetectPositionedCellTables(
        IReadOnlyList<TextLayoutEngine.TextLine> lines,
        double? pageHeight = null,
        Action<long>? consumeWork = null,
        Action? cancellationCheck = null,
        IReadOnlyList<TextLayoutEngine.TextLine>? completePageLines = null) {
        var result = new List<PdfStructuredTable>();
        var group = new List<PositionedRow>();
        int inspectedLines = 0;
        int inspectedCells = 0;
        foreach (TextLayoutEngine.TextLine line in lines.OrderByDescending(static line => line.Y)) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1);
            if (inspectedLines++ == MaximumPositionedRecoveryLines) break;
            if (!CanRecoverTableLine(line, pageHeight)) {
                AddPositionedGroup(result, group);
                group.Clear();
                continue;
            }
            PositionedRow? row = TryCreatePositionedRow(line);
            if (row == null || inspectedCells + row.Cells.Count > MaximumPositionedRecoveryCells) {
                AddPositionedGroup(result, group);
                group.Clear();
                if (row != null) break;
                continue;
            }

            inspectedCells += row.Cells.Count;
            if (group.Count > 0 &&
                (!PositionedRowsAlign(group[0], row) || HasLargeVerticalGap(group, row))) {
                AddPositionedGroup(result, group);
                group.Clear();
            }
            group.Add(row);
        }

        AddPositionedGroup(result, group);
        // Earlier band fragments must not hide their header and first row from
        // the complete wrapped-cell candidate that can supersede them.
        AddWrappedPositionedCellTables(result, completePageLines ?? lines, pageHeight, consumeWork, cancellationCheck);
        return result;
    }

    private static void AddWrappedPositionedCellTables(
        List<PdfStructuredTable> result,
        IReadOnlyList<TextLayoutEngine.TextLine> lines,
        double? pageHeight,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        var boundedLines = new List<TextLayoutEngine.TextLine>(Math.Min(lines.Count, MaximumPositionedRecoveryLines));
        var anchors = new List<(TextLayoutEngine.TextLine Line, PositionedRow Row)>();
        int inspectedCells = 0;
        for (int index = 0; index < lines.Count && boundedLines.Count < MaximumPositionedRecoveryLines; index++) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1);
            TextLayoutEngine.TextLine line = lines[index];
            boundedLines.Add(line);
            if (!CanRecoverTableLine(line, pageHeight)) continue;
            PositionedRow? row = TryCreatePositionedRow(line, useCompactGapThreshold: true);
            if (row is not { Cells.Count: >= 3 }) continue;
            if (inspectedCells + row.Cells.Count > MaximumPositionedRecoveryCells) break;
            inspectedCells += row.Cells.Count;
            anchors.Add((line, row));
        }
        anchors.Sort(static (left, right) => right.Row.Y.CompareTo(left.Row.Y));
        if (anchors.Count < 2) return;

        AddWrappedPositionedCellGroups(result, anchors, boundedLines, pageHeight, consumeWork, cancellationCheck);
    }

    private static void TryAddWrappedPositionedCellTable(
        List<PdfStructuredTable> result,
        List<(TextLayoutEngine.TextLine Line, PositionedRow Row)> anchors,
        List<TextLayoutEngine.TextLine> lines,
        Action<long>? consumeWork,
        Action? cancellationCheck,
        bool allowSingleBodyRow = false,
        bool allowUnwrappedHeader = false,
        string? leadingCaption = null) {
        cancellationCheck?.Invoke();
        if (anchors.Count < 2 ||
            anchors.Any(candidate => candidate.Row.Cells.Count != anchors[0].Row.Cells.Count)) return;

        int columnCount = anchors[0].Row.Cells.Count;
        if ((long)(anchors.Count + 1) * columnCount > MaximumPositionedRecoveryCells) return;
        consumeWork?.Invoke((long)anchors.Count * columnCount);
        double[] anchorGaps = anchors
            .Zip(anchors.Skip(1), static (upper, lower) => upper.Row.Y - lower.Row.Y)
            .Where(static gap => gap > 0D)
            .ToArray();
        if (anchorGaps.Length == 0) return;
        Array.Sort(anchorGaps);
        double rowPitch = anchorGaps[anchorGaps.Length / 2];
        if (rowPitch is < 12D or > 96D) return;

        double[] splits = new double[columnCount - 1];
        var occupiedFrom = new double[columnCount];
        var occupiedTo = new double[columnCount];
        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            occupiedFrom[columnIndex] = anchors.Min(candidate => candidate.Row.Cells[columnIndex].From);
            occupiedTo[columnIndex] = anchors.Max(candidate => candidate.Row.Cells[columnIndex].To);
            if (columnIndex > 0) {
                double previousTo = occupiedTo[columnIndex - 1];
                double currentFrom = occupiedFrom[columnIndex];
                splits[columnIndex - 1] = (previousTo + currentFrom) / 2D;
            }
        }

        double left = occupiedFrom[0];
        double right = occupiedTo[columnCount - 1];
        var columns = new List<PdfStructuredTableColumn>(columnCount);
        double columnLeft = left;
        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            double columnRight = columnIndex < splits.Length ? splits[columnIndex] : right;
            columns.Add(new PdfStructuredTableColumn { From = columnLeft, To = columnRight });
            columnLeft = columnRight;
        }
        string[] firstAnchorCells = anchors[0].Row.Cells
            .Select(static cell => ContentStructureExtractor.NormalizeShattered(cell.Text).Trim())
            .ToArray();
        var anchorLines = new HashSet<TextLayoutEngine.TextLine>(anchors.Select(static anchor => anchor.Line));
        bool hasWrappedBodyEvidence = false;
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            consumeWork?.Invoke(1);
            if ((lineIndex & 255) == 0) cancellationCheck?.Invoke();
            TextLayoutEngine.TextLine line = lines[lineIndex];
            if (line.Y < anchors[0].Row.Y &&
                line.Y > anchors[anchors.Count - 1].Row.Y - rowPitch / 2D &&
                line.XEnd >= left && line.XStart <= right &&
                !anchorLines.Contains(line)) {
                hasWrappedBodyEvidence = true;
                break;
            }
        }
        bool firstAnchorIsHeader = (anchors.Count >= 3 || allowSingleBodyRow) &&
            LooksLikeHeaderRow(firstAnchorCells) &&
            (HasEmphasizedText(anchors[0].Line) || hasWrappedBodyEvidence && !firstAnchorCells.Any(IsTabularValue));
        List<TextLayoutEngine.TextLine> headerLines;
        int firstBodyAnchorIndex;
        if (firstAnchorIsHeader) {
            headerLines = new List<TextLayoutEngine.TextLine> { anchors[0].Line };
            firstBodyAnchorIndex = 1;
            AddHeaderLinesBelow(headerLines, lines, anchors[1].Row.Y, anchors.Count > 2 ? Math.Max(rowPitch, anchors[1].Row.Y - anchors[2].Row.Y) : rowPitch, left, right, consumeWork, cancellationCheck);
        } else {
            double headerBottom = anchors[0].Row.Y + rowPitch / 2D;
            double headerTop = anchors[0].Row.Y + rowPitch;
            headerLines = SelectWrappedCellLines(
                lines,
                headerBottom,
                headerTop,
                left,
                right,
                consumeWork,
                cancellationCheck);
            if (headerLines.Count == 0) return;
            firstBodyAnchorIndex = 0;
        }
        (string[] Header, TextLayoutEngine.TextLine HeaderSource) = MergeWrappedCellLines(
            headerLines,
            splits,
            firstAnchorIsHeader ? anchors[0].Row.Y : anchors[0].Row.Y + rowPitch);
        if (!LooksLikeHeaderRow(Header)) return;

        var table = new PdfStructuredTable {
            YTop = headerLines.Max(static line => line.Y),
            YBottom = anchors[anchors.Count - 1].Row.Y - rowPitch / 2D,
            Kind = "wrapped-positioned-cells-bounded",
            LeadingCaption = firstAnchorIsHeader ? leadingCaption : null
        };
        table.MutableColumns.AddRange(columns);
        table.MutableRows.Add(Header);
        var sourceLines = new List<TextLayoutEngine.TextLine> { HeaderSource };
        var sourceRuns = new List<PdfTextSpan>(HeaderSource.Spans);
        bool hasCategoricalHeaderEvidence = firstAnchorIsHeader &&
            ((anchors.Count >= 4 && HasEmphasizedText(anchors[0].Line)) || (leadingCaption != null && hasWrappedBodyEvidence));
        double firstBodyY = anchors[firstBodyAnchorIndex].Row.Y;
        double headerBodyBoundary = (headerLines.Min(static line => line.Y) + firstBodyY) / 2D;
        HashSet<int> centeredAnchors = FindCenteredWrappedAnchors(anchors, lines, splits,
            firstBodyAnchorIndex, headerBodyBoundary, rowPitch, left, right, consumeWork, cancellationCheck);

        for (int anchorIndex = firstBodyAnchorIndex; anchorIndex < anchors.Count; anchorIndex++) {
            cancellationCheck?.Invoke();
            // Leading body text establishes centred anchors. Otherwise a full
            // baseline starts its row, whose wrapped lines precede the next anchor.
            double upper = !centeredAnchors.Contains(anchorIndex) ? anchors[anchorIndex].Row.Y + 1.5D
                : anchorIndex == firstBodyAnchorIndex ? headerBodyBoundary
                : (anchors[anchorIndex - 1].Row.Y + anchors[anchorIndex].Row.Y) / 2D;
            double lower = anchorIndex + 1 < anchors.Count
                ? !centeredAnchors.Contains(anchorIndex + 1) ? anchors[anchorIndex + 1].Row.Y + 1.5D
                    : (anchors[anchorIndex].Row.Y + anchors[anchorIndex + 1].Row.Y) / 2D
                : anchors[anchorIndex].Row.Y - rowPitch / 2D;
            List<TextLayoutEngine.TextLine> bodyLines = SelectWrappedCellLines(
                lines,
                lower,
                upper,
                left,
                right,
                consumeWork,
                cancellationCheck);
            if (bodyLines.Count == 0) return;
            List<List<TextLayoutEngine.TextLine>> sparseRows = centeredAnchors.Contains(anchorIndex)
                ? new List<List<TextLayoutEngine.TextLine>>()
                : TakeSparseRowsBelowAnchor(bodyLines, anchors[anchorIndex].Row.Y, rowPitch);
            (string[] Row, TextLayoutEngine.TextLine Source) = MergeWrappedCellLines(
                bodyLines,
                splits,
                anchors[anchorIndex].Row.Y);
            if (Row.Count(static cell => !string.IsNullOrWhiteSpace(cell)) != columnCount ||
                !Row.Any(IsTabularValue) && !hasCategoricalHeaderEvidence) return;
            table.MutableRows.Add(Row);
            sourceLines.Add(Source);
            sourceRuns.AddRange(Source.Spans);
            foreach (List<TextLayoutEngine.TextLine> sparseRow in sparseRows) {
                (string[] SparseCells, TextLayoutEngine.TextLine SparseSource) = MergeWrappedCellLines(
                    sparseRow,
                    splits,
                    sparseRow[0].Y);
                table.MutableRows.Add(SparseCells);
                sourceLines.Add(SparseSource);
                sourceRuns.AddRange(SparseSource.Spans);
            }
        }

        AppendTrailingPartialNumericRows(
            table,
            sourceLines,
            sourceRuns,
            lines,
            splits,
            left,
            right,
            anchors[anchors.Count - 1].Row.Y,
            rowPitch,
            consumeWork,
            cancellationCheck);

        table.SourceLines = sourceLines;
        table.SourceRuns = sourceRuns.Distinct().ToArray();
        if (!HasValidatedRows(table, sourceLines) ||
            result.Any(existing => IsSubsumedByPositionedTable(table, existing, consumeWork, cancellationCheck))) return;
        result.RemoveAll(existing => IsSubsumedByPositionedTable(existing, table, consumeWork, cancellationCheck));
        result.Add(table);
    }

    /// <summary>
    /// Adds the lines that go on below the names of the columns, such as units. They stand closer to the names, and to each
    /// other, than to the first row, so they aren't the first lines of its cells. Those are also closer to it than the next row is.
    /// </summary>
    private static void AddHeaderLinesBelow(
        List<TextLayoutEngine.TextLine> headerLines,
        IReadOnlyList<TextLayoutEngine.TextLine> lines,
        double firstRowY,
        double rowDistance,
        double left,
        double right,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        double y = headerLines[0].Y;
        List<TextLayoutEngine.TextLine> below = SelectWrappedCellLines(lines, firstRowY + 1.5D, y - 1.5D, left, right, consumeWork, cancellationCheck);
        if (below.Count == 0 || below.Min(static line => line.Y) - firstRowY < rowDistance * 0.9D) return;
        foreach (TextLayoutEngine.TextLine line in below.OrderByDescending(static line => line.Y)) {
            if (y - line.Y > line.Spans.Max(static span => span.FontSize) * 1.9D || y - line.Y > line.Y - firstRowY ||
                line.Spans.Any(static span => IsFigure(span.Text))) return;
            headerLines.Add(line);
            y = line.Y;
        }
    }

    /// <summary>
    /// Removes from <paramref name="bodyLines"/> the lines that start a sparse row of their own. A wrapped cell line
    /// sits a line height below the text above it, whereas a row that leaves the anchor columns empty sits a full
    /// row pitch below. Lines under such a row stay with it as its own wrapped text.
    /// </summary>
    private static List<List<TextLayoutEngine.TextLine>> TakeSparseRowsBelowAnchor(
        List<TextLayoutEngine.TextLine> bodyLines,
        double anchorY,
        double rowPitch) {
        var sparseRows = new List<List<TextLayoutEngine.TextLine>>();
        double fontSize = bodyLines.SelectMany(static line => line.Spans).Select(static span => span.FontSize).DefaultIfEmpty(10D).Max();
        double rowGap = Math.Max(rowPitch * 0.9D, fontSize * 1.6D);
        double previousY = anchorY;
        for (int index = 0; index < bodyLines.Count;) {
            TextLayoutEngine.TextLine line = bodyLines[index];
            if (line.Y < previousY && previousY - line.Y >= rowGap) {
                sparseRows.Add(new List<TextLayoutEngine.TextLine> { line });
                bodyLines.RemoveAt(index);
            } else if (sparseRows.Count > 0) {
                sparseRows[sparseRows.Count - 1].Add(line);
                bodyLines.RemoveAt(index);
            } else {
                index++;
            }
            previousY = Math.Min(previousY, line.Y);
        }
        return sparseRows;
    }

    private static void AppendTrailingPartialNumericRows(
        PdfStructuredTable table,
        List<TextLayoutEngine.TextLine> sourceLines,
        List<PdfTextSpan> sourceRuns,
        IReadOnlyList<TextLayoutEngine.TextLine> lines,
        double[] splits,
        double left,
        double right,
        double lastAnchorY,
        double rowPitch,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        int columnCount = splits.Length + 1;
        double currentAnchorY = lastAnchorY;
        while (table.Rows.Count < MaximumPositionedRecoveryLines &&
               (long)(table.Rows.Count + 1) * columnCount <= MaximumPositionedRecoveryCells &&
               TryFindTrailingNumericAnchor(
                   lines,
                   splits,
                   columnCount,
                   currentAnchorY,
                   rowPitch,
                   consumeWork,
                   cancellationCheck,
                   out TextLayoutEngine.TextLine numericAnchor)) {
            double upper = (currentAnchorY + numericAnchor.Y) / 2D;
            double lower = numericAnchor.Y - rowPitch / 2D;
            List<TextLayoutEngine.TextLine> bodyLines = SelectWrappedCellLines(
                lines,
                lower,
                upper,
                left,
                right,
                consumeWork,
                cancellationCheck);
            if (bodyLines.Count == 0) return;
            (string[] Row, TextLayoutEngine.TextLine Source) = MergeWrappedCellLines(
                bodyLines,
                splits,
                numericAnchor.Y);
            if (Row.Count(static cell => !string.IsNullOrWhiteSpace(cell)) != columnCount ||
                !Row.Any(IsTabularValue)) return;

            table.MutableRows.Add(Row);
            table.YBottom = lower;
            sourceLines.Add(Source);
            sourceRuns.AddRange(Source.Spans);
            currentAnchorY = numericAnchor.Y;
        }
    }

    private static bool TryFindTrailingNumericAnchor(
        IReadOnlyList<TextLayoutEngine.TextLine> lines,
        double[] splits,
        int columnCount,
        double currentAnchorY,
        double rowPitch,
        Action<long>? consumeWork,
        Action? cancellationCheck,
        out TextLayoutEngine.TextLine anchor) {
        anchor = null!;
        double expectedY = currentAnchorY - rowPitch;
        double tolerance = Math.Max(6D, rowPitch * 0.4D);
        double bestDistance = double.MaxValue;
        List<double> splitPositions = splits.ToList();
        for (int index = 0; index < lines.Count; index++) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1);
            TextLayoutEngine.TextLine line = lines[index];
            double distance = Math.Abs(line.Y - expectedY);
            if (distance > tolerance || distance >= bestDistance) continue;
            string[] cells = SplitBySplits(line, splitPositions);
            int firstPopulated = Array.FindIndex(cells, static cell => !string.IsNullOrWhiteSpace(cell));
            if (firstPopulated != columnCount - 3 ||
                PdfUnicodeScalarAnalysis.CountDecimalDigits(cells[firstPopulated]) == 0 ||
                cells.Skip(firstPopulated + 1).Any(static cell => string.IsNullOrWhiteSpace(cell) || !IsTabularValue(cell))) {
                continue;
            }
            anchor = line;
            bestDistance = distance;
        }
        return anchor != null;
    }

    private static List<TextLayoutEngine.TextLine> SelectWrappedCellLines(
        IReadOnlyList<TextLayoutEngine.TextLine> lines,
        double lowerY,
        double upperY,
        double left,
        double right,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        var selected = new List<TextLayoutEngine.TextLine>();
        for (int index = 0; index < lines.Count; index++) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1);
            TextLayoutEngine.TextLine line = lines[index];
            if (line.Y <= lowerY || line.Y > upperY) continue;
            List<PdfTextSpan> inBounds = line.Spans
                .Where(span => {
                    double spanEnd = span.X + Math.Max(0D, span.Advance);
                    return !string.IsNullOrWhiteSpace(span.Text) &&
                        spanEnd >= left - 4D &&
                        span.X <= right + 4D;
                })
                .ToList();
            if (inBounds.Count == 0) continue;
            selected.Add(inBounds.Count == line.Spans.Count
                ? line
                : new TextLayoutEngine.TextLine(
                    line.Y,
                    inBounds.Min(static span => span.X),
                    inBounds.Max(static span => span.X + Math.Max(0D, span.Advance)),
                    ComposeCell(inBounds, line.ReadingDirection),
                    inBounds,
                    line.ReadingDirection));
        }
        selected.Sort(static (upper, lower) => lower.Y.CompareTo(upper.Y));
        return selected;
    }

    private static (string[] Cells, TextLayoutEngine.TextLine SourceLine) MergeWrappedCellLines(
        List<TextLayoutEngine.TextLine> lines,
        double[] splits,
        double baselineY) {
        var splitPositions = new List<double>(splits);
        string[] cells = new string[splits.Length + 1];
        // Wrapped fragments of one cell join with a single space; a cell with one fragment keeps its string.
        System.Text.StringBuilder?[]? joined = null;
        int sourceRunCount = 0;
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            sourceRunCount += lines[lineIndex].Spans.Count;
            string[] lineCells = SplitBySplits(lines[lineIndex], splitPositions);
            for (int columnIndex = 0; columnIndex < lineCells.Length; columnIndex++) {
                string value = lineCells[columnIndex];
                if (value.Length == 0) continue;
                string? existing = cells[columnIndex];
                if (string.IsNullOrEmpty(existing)) {
                    cells[columnIndex] = value;
                    continue;
                }
                joined ??= new System.Text.StringBuilder?[cells.Length];
                (joined[columnIndex] ??= new System.Text.StringBuilder(existing)).Append(' ').Append(value);
            }
        }
        for (int columnIndex = 0; columnIndex < cells.Length; columnIndex++) {
            cells[columnIndex] = joined?[columnIndex]?.ToString() ?? cells[columnIndex] ?? string.Empty;
        }

        var sourceRuns = new List<PdfTextSpan>(sourceRunCount);
        var starts = new PdfDoubleAggregate();
        var ends = new PdfDoubleAggregate();
        foreach (TextLayoutEngine.TextLine line in lines) {
            foreach (PdfTextSpan span in line.Spans) {
                sourceRuns.Add(span);
                starts.Add(span.X);
                ends.Add(span.X + Math.Max(0D, span.Advance));
            }
        }
        var text = new System.Text.StringBuilder();
        foreach (string cell in cells) {
            if (cell.Length == 0) continue;
            if (text.Length > 0) text.Append(' ');
            text.Append(cell);
        }
        return (cells, new TextLayoutEngine.TextLine(
            baselineY,
            starts.Minimum,
            ends.Maximum,
            text.ToString(),
            sourceRuns));
    }

    private static readonly object NoPositionedRow = new();

    /// <summary>
    /// The number of cells <see cref="CreatePositionedRow"/> forms from the line, or more than the column limit when
    /// it reaches that limit before the line ends.
    /// </summary>
    private static int CountPositionedCells(TextLayoutEngine.TextLine line, bool useCompactGapThreshold) {
        int cells = 0;
        bool cellHasText = false;
        for (int index = 0; index < line.Spans.Count; index++) {
            PdfTextSpan span = line.Spans[index];
            if (index > 0) {
                PdfTextSpan previous = line.Spans[index - 1];
                double gap = span.X - (previous.X + Math.Max(0D, previous.Advance));
                if (gap > (useCompactGapThreshold
                    ? GetCompactCellGapThreshold(previous, span)
                    : GetCellGapThreshold(previous, span))) {
                    cells++;
                    cellHasText = false;
                }
            }
            if (!string.IsNullOrEmpty(span.Text)) cellHasText = true;
            if (cells == MaximumPositionedRecoveryColumns) return MaximumPositionedRecoveryColumns + 1;
        }
        return cellHasText ? cells + 1 : cells;
    }

    private static PositionedRow? TryCreatePositionedRow(
        TextLayoutEngine.TextLine line,
        bool useCompactGapThreshold = false) {
        object? cached = useCompactGapThreshold ? line.CompactPositionedCells : line.PositionedCells;
        if (cached is not null) return cached as PositionedRow;
        PositionedRow? row = CreatePositionedRow(line, useCompactGapThreshold);
        if (useCompactGapThreshold) line.CompactPositionedCells = row ?? NoPositionedRow;
        else line.PositionedCells = row ?? NoPositionedRow;
        return row;
    }

    // Rows and their cells are never changed after they are built, so callers can share one.
    private static PositionedRow? CreatePositionedRow(
        TextLayoutEngine.TextLine line,
        bool useCompactGapThreshold) {
        if (line.Spans.Count < 2) return null;
        // Most lines are one cell; count the cells first so those build no cell text or runs.
        int cellCount = CountPositionedCells(line, useCompactGapThreshold);
        if (cellCount is < 2 or > MaximumPositionedRecoveryColumns) return null;
        var cells = new List<PositionedCell>(cellCount);
        // Only whether the cell has text and its last character decide spacing; the text itself comes from ComposeCell.
        int cellLength = 0;
        char cellLastCharacter = '\0';
        var sourceRuns = new List<PdfTextSpan>();
        double from = 0D;
        double to = 0D;
        double lastSpanStart = 0D;
        for (int index = 0; index < line.Spans.Count; index++) {
            PdfTextSpan span = line.Spans[index];
            bool split = false;
            double gap = 0D;
            if (index > 0) {
                PdfTextSpan previous = line.Spans[index - 1];
                double previousEnd = previous.X + Math.Max(0D, previous.Advance);
                gap = span.X - previousEnd;
                split = gap > (useCompactGapThreshold
                    ? GetCompactCellGapThreshold(previous, span)
                    : GetCellGapThreshold(previous, span));
            }

            if (split) {
                cells.Add(new PositionedCell(from, to, lastSpanStart, ComposeCell(sourceRuns, line.ReadingDirection), sourceRuns.ToArray()));
                cellLength = 0;
                sourceRuns.Clear();
            } else if (gap > 1D && cellLength > 0 && cellLastCharacter != ' ') {
                cellLength++;
                cellLastCharacter = ' ';
            }

            if (cellLength == 0) from = span.X;
            string text = span.Text;
            if (!string.IsNullOrEmpty(text)) {
                cellLength += text.Length;
                cellLastCharacter = text[text.Length - 1];
            }
            sourceRuns.Add(span);
            to = span.X + Math.Max(0D, span.Advance);
            lastSpanStart = span.X;
            if (cells.Count == MaximumPositionedRecoveryColumns) return null;
        }

        if (cellLength > 0) cells.Add(new PositionedCell(from, to, lastSpanStart, ComposeCell(sourceRuns, line.ReadingDirection), sourceRuns.ToArray()));
        return cells.Count is >= 2 and <= MaximumPositionedRecoveryColumns
            ? new PositionedRow(line.Y, cells)
            : null;
    }

    private static bool PositionedRowsAlign(PositionedRow expected, PositionedRow current) {
        if (expected.Cells.Count != current.Cells.Count) return false;
        for (int index = 0; index < expected.Cells.Count; index++) {
            PositionedCell expectedCell = expected.Cells[index];
            PositionedCell currentCell = current.Cells[index];
            bool leftAligned = Math.Abs(expectedCell.From - currentCell.From) <= 16D;
            bool centerAligned = Math.Abs(
                (expectedCell.From + expectedCell.To) / 2D -
                (currentCell.From + currentCell.To) / 2D) <= 16D;
            bool rightAligned = Math.Abs(expectedCell.To - currentCell.To) <= 16D;
            if (!leftAligned && !centerAligned && !rightAligned) return false;
        }
        return true;
    }

    private static bool HasLargeVerticalGap(List<PositionedRow> rows, PositionedRow current) {
        if (rows.Count < 2) return false;
        double gap = rows[rows.Count - 1].Y - current.Y;
        if (gap <= 36D) return false;

        var priorGaps = new List<double>(rows.Count - 1);
        for (int index = 1; index < rows.Count; index++) {
            double priorGap = rows[index - 1].Y - rows[index].Y;
            if (priorGap > 0D) priorGaps.Add(priorGap);
        }
        if (priorGaps.Count == 0) return gap > 48D;
        priorGaps.Sort();
        double median = priorGaps[priorGaps.Count / 2];
        return gap > Math.Max(36D, median * 2.5D);
    }

    private static void AddPositionedGroup(List<PdfStructuredTable> result, List<PositionedRow> rows) {
        if (rows.Count < 3 || !LooksLikePositionedTable(rows)) return;
        if (TryPartitionPositionedRows(rows, out List<PositionedRow>? left, out List<PositionedRow>? right)) {
            AddPositionedGroup(result, left);
            AddPositionedGroup(result, right);
            return;
        }
        var table = new PdfStructuredTable {
            YTop = rows[0].Y,
            YBottom = rows[rows.Count - 1].Y,
            Kind = "positioned-cells-bounded"
        };
        for (int columnIndex = 0; columnIndex < rows[0].Cells.Count; columnIndex++) {
            table.MutableColumns.Add(new PdfStructuredTableColumn {
                From = rows.Min(row => row.Cells[columnIndex].From),
                To = rows.Max(row => row.Cells[columnIndex].To)
            });
        }
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            table.MutableRows.Add(rows[rowIndex].Cells.Select(static cell => cell.Text).ToArray());
        }
        table.SourceRuns = rows
            .SelectMany(static row => row.Cells)
            .SelectMany(static cell => cell.SourceRuns)
            .Distinct()
            .ToArray();
        if (!HasHangingListColumnEvidence(table) && !HasNarrativeColumnEvidence(table)) result.Add(table);
    }

    private static bool TryPartitionPositionedRows(
        List<PositionedRow> rows,
        out List<PositionedRow> left,
        out List<PositionedRow> right) {
        left = new List<PositionedRow>();
        right = new List<PositionedRow>();
        int columnCount = rows[0].Cells.Count;
        if (columnCount < 4 || rows.Any(row => row.Cells.Count != columnCount)) return false;

        int bestSplit = -1;
        double bestRatio = 0D;
        for (int split = 2; split <= columnCount - 2; split++) {
            var boundaryGaps = new List<double>(rows.Count);
            var otherGaps = new List<double>(rows.Count * Math.Max(1, columnCount - 2));
            foreach (PositionedRow row in rows) {
                for (int index = 1; index < row.Cells.Count; index++) {
                    double gap = Math.Max(0D, row.Cells[index].From - row.Cells[index - 1].To);
                    if (index == split) boundaryGaps.Add(gap);
                    else otherGaps.Add(gap);
                }
            }

            double boundary = Median(boundaryGaps);
            double typical = Median(otherGaps);
            if (boundary < Math.Max(72D, typical * 2D)) continue;
            double ratio = boundary / Math.Max(1D, typical);
            if (ratio > bestRatio) {
                bestRatio = ratio;
                bestSplit = split;
            }
        }
        if (bestSplit < 0) return false;

        foreach (PositionedRow row in rows) {
            left.Add(new PositionedRow(row.Y, row.Cells.Take(bestSplit).ToList()));
            right.Add(new PositionedRow(row.Y, row.Cells.Skip(bestSplit).ToList()));
        }
        if (LooksLikePositionedTable(left) && LooksLikePositionedTable(right)) return true;
        left.Clear();
        right.Clear();
        return false;
    }

    private static double Median(List<double> values) {
        if (values.Count == 0) return 0D;
        values.Sort();
        int middle = values.Count / 2;
        return (values.Count & 1) == 0
            ? (values[middle - 1] + values[middle]) / 2D
            : values[middle];
    }

    private static bool LooksLikePositionedTable(List<PositionedRow> rows) {
        string[] header = rows[0].Cells.Select(static cell => cell.Text).ToArray();
        if (!LooksLikeHeaderRow(header)) return false;
        for (int rowIndex = 1; rowIndex < rows.Count; rowIndex++) {
            for (int columnIndex = 0; columnIndex < rows[rowIndex].Cells.Count; columnIndex++) {
                string value = rows[rowIndex].Cells[columnIndex].Text;
                if (HasManyDigits(value)) return true;
            }
        }
        return HasTextualGridEvidence(rows);
    }

    private static bool HasTextualGridEvidence(List<PositionedRow> rows) {
        // Header plus at least three compact, consistently aligned body rows is
        // language-neutral evidence for categorical tables without numeric cells.
        if (rows.Count < 4) return false;
        int columnCount = rows[0].Cells.Count;
        if (columnCount < 2 || rows.Any(row => row.Cells.Count != columnCount)) return false;

        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
                PositionedCell cell = rows[rowIndex].Cells[columnIndex];
                string value = ContentStructureExtractor.NormalizeShattered(cell.Text).Trim();
                if (value.Length == 0 ||
                    cell.OccupiedWidthInFontSizes > MaximumCompactCellWidthInFontSizes) {
                    return false;
                }
            }
        }

        var gaps = new List<double>(rows.Count - 1);
        for (int rowIndex = 1; rowIndex < rows.Count; rowIndex++) {
            double gap = rows[rowIndex - 1].Y - rows[rowIndex].Y;
            if (gap <= 0D) return false;
            gaps.Add(gap);
        }
        double medianGap = Median(gaps);
        double tolerance = Math.Max(3D, medianGap * 0.35D);
        return gaps.All(gap => Math.Abs(gap - medianGap) <= tolerance);
    }

    private sealed class PositionedRow {
        internal PositionedRow(double y, List<PositionedCell> cells) {
            Y = y;
            Cells = cells;
        }
        internal double Y { get; }
        internal List<PositionedCell> Cells { get; }
    }

    private readonly struct PositionedCell {
        internal PositionedCell(
            double from,
            double to,
            double lastSpanStart,
            string text,
            IReadOnlyList<PdfTextSpan> sourceRuns) {
            From = from;
            To = to;
            LastSpanStart = lastSpanStart;
            Text = text;
            SourceRuns = sourceRuns;
        }
        internal double From { get; }
        internal double To { get; }
        internal double LastSpanStart { get; }
        internal string Text { get; }
        internal IReadOnlyList<PdfTextSpan> SourceRuns { get; }
        internal double OccupiedWidthInFontSizes {
            get {
                double fontSize = 0D;
                for (int index = 0; index < SourceRuns.Count; index++) {
                    fontSize = Math.Max(fontSize, SourceRuns[index].FontSize);
                }
                return fontSize > 0D
                    ? Math.Max(0D, To - From) / fontSize
                    : double.PositiveInfinity;
            }
        }
    }

}
