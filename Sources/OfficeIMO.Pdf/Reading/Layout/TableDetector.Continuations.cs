namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    /// <summary>
    /// Joins table pieces that the band detector cut apart. Band detection breaks a table wherever a row is
    /// taller than the usual pitch (a wrapped cell) or a row leaves a column empty, which leaves several small
    /// tables with the same columns stacked directly above each other. Pieces join when they share column
    /// geometry, sit within a few row pitches of each other and no other text lies between them.
    /// </summary>
    internal static void MergeStackedTablePieces(
        List<PdfStructuredTable> tables,
        IReadOnlyList<TextLayoutEngine.TextLine> pageLines,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        if (tables.Count < 2) return;
        tables.Sort(static (first, second) => second.YTop.CompareTo(first.YTop));
        for (int index = 0; index + 1 < tables.Count;) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1);
            PdfStructuredTable upper = tables[index];
            PdfStructuredTable lower = tables[index + 1];
            if (!CanMergeStackedPieces(upper, lower, pageLines, out List<TextLayoutEngine.TextLine> between, consumeWork)) {
                index++;
                continue;
            }
            // Each piece is measured against its own columns, so before their lines are joined.
            double[]? boundaries = FindSharedBoundaries(upper, lower);
            if (between.Count > 0) AddRowsBetween(upper, between);
            upper.MutableRows.AddRange(lower.Rows);
            upper.SourceLines = upper.SourceLines.Concat(lower.SourceLines).ToList();
            upper.SourceRuns = upper.SourceRuns.Concat(lower.SourceRuns).Distinct().ToArray();
            upper.YBottom = lower.YBottom;
            for (int column = 0; column < upper.Columns.Count; column++) {
                upper.Columns[column].From = Math.Min(upper.Columns[column].From, lower.Columns[column].From);
                upper.Columns[column].To = Math.Max(upper.Columns[column].To, lower.Columns[column].To);
                upper.Columns[column].VisualBounds = null;
            }
            for (int column = 0; boundaries is not null && column < boundaries.Length; column++)
                upper.Columns[column].To = upper.Columns[column + 1].From = boundaries[column];
            upper.VisualBounds = null;
            tables.RemoveAt(index + 1);
        }
    }

    /// <summary>
    /// Adds the label row directly above a table when the band detector left it out, typically because its labels
    /// sit far apart (and so form several lines) or the row is taller than the body rows. The row must lie within a
    /// couple of row pitches above the table, fit its columns and contain labels rather than values.
    /// </summary>
    internal static void AttachDetachedHeaderRows(
        List<PdfStructuredTable> tables,
        IReadOnlyList<TextLayoutEngine.TextLine> pageLines,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        if (tables.Count == 0) return;
        var owned = new HashSet<TextLayoutEngine.TextLine>(tables.SelectMany(static table => table.SourceLines));
        foreach (PdfStructuredTable table in tables) {
            cancellationCheck?.Invoke();
            if (string.Equals(table.Kind, "leaders", StringComparison.Ordinal) || table.Columns.Count < 2 ||
                table.SourceLines.Count < 2 || table.Rows.Count != table.SourceLines.Count) continue;
            double pitch = EstimateRowPitch(table, table);
            // Header labels may start left of right-aligned first-column values ("#" over "1", "2", ...).
            double slack = Math.Max(24D, pitch * 1.5D);
            double left = table.Columns[0].From - slack;
            double right = table.Columns[table.Columns.Count - 1].To + slack;
            double firstRowY = table.SourceLines.Max(static line => line.Y);
            // The subscripts of a label such as "q" with an "x" below it reach further down than its line.
            TextLayoutEngine.TextLine[] candidates = pageLines
                .Where(line => !owned.Contains(line) && line.Y > firstRowY + 0.5D && line.Y - firstRowY <= pitch * 3D &&
                    line.Spans.Min(static span => span.Y) - firstRowY <= pitch * 2D + (table.Columns.Count >= 3 ? 0.5D : 0D) &&
                    line.XStart >= left && line.XEnd <= right && !string.IsNullOrWhiteSpace(line.Text))
                .ToArray();
            consumeWork?.Invoke(candidates.Length + 1);
            if (candidates.Length == 0) continue;
            double headerY = candidates.Min(static line => line.Y);
            TextLayoutEngine.TextLine[] row = candidates.Where(line => Math.Abs(line.Y - headerY) <= 1.5D).ToArray();
            // The heading of the first section can stand on a line of its own between the labels and the rows. A label whose
            // baseline is only a little off belongs to theirs.
            TextLayoutEngine.TextLine? section = null;
            if (row.Length < candidates.Length && row.Length == 1 && table.Columns.Count >= 3 && row[0].XEnd <= table.Columns[0].To &&
                candidates.All(line => ReferenceEquals(line, row[0]) || line.Y - row[0].Y >= pitch * 0.6D)) {
                section = row[0];
                candidates = candidates.Where(line => !ReferenceEquals(line, section)).ToArray();
                headerY = candidates.Min(static line => line.Y);
                row = candidates.Where(line => Math.Abs(line.Y - headerY) <= 1.5D).ToArray();
            }
            if (row.Length != candidates.Length) continue;
            TextLayoutEngine.TextLine? header = row.Length == 1 ? row[0] : TryCombineSameBaselineLines(row.ToList());
            if (header is null) continue;
            // A nearby list's marker and text are two spans, but they are not column labels.
            if (ContentStructureExtractor.TryParseListItemText(header.Text, out _, out _, out _)) continue;
            string[] cells = AssignHeaderSpansToColumns(table, header);
            int filled = cells.Count(static cell => !string.IsNullOrWhiteSpace(cell));
            if (filled < 2 || filled * 2 < cells.Length || !LooksLikeHeaderLabels(cells)) continue;
            // Nearest-column assignment alone can split adjacent prose runs into
            // labels. Require actual cell gaps using the existing compact geometry.
            PositionedRow? positioned = TryCreatePositionedRow(header, useCompactGapThreshold: true);
            if (positioned == null || positioned.Cells.Count < filled) continue;
            var sourceLines = new List<TextLayoutEngine.TextLine>(table.SourceLines.Count + 2) { header };
            if (section is not null) {
                var label = new string[cells.Length];
                for (int column = 0; column < label.Length; column++) label[column] = column == 0 ? section.Text.Trim() : string.Empty;
                table.MutableRows.Insert(0, label);
                sourceLines.Add(section);
                table.SourceRuns = section.Spans.Concat(table.SourceRuns).Distinct().ToArray();
                owned.Add(section);
            }
            table.MutableRows.Insert(0, cells);
            sourceLines.AddRange(table.SourceLines);
            table.SourceLines = sourceLines;
            table.SourceRuns = header.Spans.Concat(table.SourceRuns).Distinct().ToArray();
            table.YTop = Math.Max(table.YTop, header.Y);
            table.VisualBounds = null;
            foreach (TextLayoutEngine.TextLine line in row) owned.Add(line);
        }
    }

    /// <summary>
    /// Header labels are often centred or right-aligned over their column, so a label can start left of the
    /// boundary between body cells. Each label span goes to the column whose centre is nearest its own centre.
    /// </summary>
    private static string[] AssignHeaderSpansToColumns(PdfStructuredTable table, TextLayoutEngine.TextLine header) {
        var fragments = new List<PdfTextSpan>[table.Columns.Count];
        for (int index = 0; index < fragments.Length; index++) fragments[index] = new List<PdfTextSpan>();
        foreach (PdfTextSpan span in header.Spans) {
            double center = span.X + Math.Max(0D, span.Advance) / 2D;
            int best = 0;
            double bestDistance = double.MaxValue;
            for (int column = 0; column < table.Columns.Count; column++) {
                double columnCenter = (table.Columns[column].From + table.Columns[column].To) / 2D;
                double distance = Math.Abs(center - columnCenter);
                if (distance < bestDistance) {
                    best = column;
                    bestDistance = distance;
                }
            }
            fragments[best].Add(span);
        }
        return fragments.Select(fragment => ComposeCell(fragment, header.ReadingDirection)).ToArray();
    }

    /// <summary>
    /// Extends a table downwards with rows the band detector could not see: rows whose cells wrap onto several
    /// lines, or rows that leave some columns empty. Each following baseline is split at the table's column
    /// boundaries; a line closer to the previous one than a row pitch continues the cells above it.
    /// </summary>
    internal static void AbsorbWrappedRows(
        List<PdfStructuredTable> tables,
        IReadOnlyList<TextLayoutEngine.TextLine> pageLines,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        if (tables.Count == 0) return;
        var owned = new HashSet<TextLayoutEngine.TextLine>(tables.SelectMany(static table => table.SourceLines));
        var absorbedTables = new HashSet<PdfStructuredTable>();
        foreach (PdfStructuredTable table in tables) {
            cancellationCheck?.Invoke();
            if (absorbedTables.Contains(table) ||
                string.Equals(table.Kind, "leaders", StringComparison.Ordinal) || table.Columns.Count < 2 ||
                table.SourceLines.Count < 2 || table.Rows.Count < 2) continue;
            // Fragments found below this table (single wrapped rows) may already be small tables of their own.
            var fragmentLines = new HashSet<TextLayoutEngine.TextLine>(tables
                .Where(other => !ReferenceEquals(other, table) && !absorbedTables.Contains(other) &&
                    !string.Equals(other.Kind, "leaders", StringComparison.Ordinal) && other.YTop < table.YBottom)
                .SelectMany(static other => other.SourceLines));
            double fontSize = table.SourceLines.SelectMany(static line => line.Spans).Select(static span => span.FontSize).DefaultIfEmpty(10D).Max();
            double pitch = Math.Max(EstimateRowPitch(table, table), fontSize * 1.6D);
            double left = table.Columns[0].From - 4D;
            double right = table.Columns[table.Columns.Count - 1].To + Math.Max(24D, fontSize * 2D);
            // A wrapped cell line sits clearly closer to the line above than the table's row pitch.
            double tablePitch = EstimateRowPitch(table, table);
            double lineGap = Math.Min(fontSize * 1.6D, tablePitch * 0.75D);
            // Wrapped cell text the band detector already folded into a row is owned through its runs.
            var tableRuns = new HashSet<PdfTextSpan>(table.SourceRuns);
            double cursor = Math.Min(table.SourceLines.Min(static line => line.Y),
                table.SourceRuns.Count == 0 ? double.MaxValue : table.SourceRuns.Min(static run => run.Y));
            var lines = new List<TextLayoutEngine.TextLine>(table.SourceLines);
            var consumed = new HashSet<TextLayoutEngine.TextLine>();
            int added = 0;
            while (added < MaximumRulingSegments) {
                consumeWork?.Invoke(1);
                double maximumGap = Math.Max(pitch * 1.8D, fontSize * 4.5D);
                TextLayoutEngine.TextLine[] below = pageLines
                    .Where(line => (!owned.Contains(line) || fragmentLines.Contains(line)) && !line.Spans.All(tableRuns.Contains) &&
                        line.Y < cursor - 0.5D && cursor - line.Y <= maximumGap &&
                        line.XEnd > left && line.XStart < right && !string.IsNullOrWhiteSpace(line.Text))
                    .ToArray();
                if (below.Length == 0) break;
                double rowY = below.Max(static line => line.Y);
                // Text anywhere else on the page between the table and this line (a margin note, a label) ends it.
                bool interrupted = pageLines.Any(line => !owned.Contains(line) && !line.Spans.All(tableRuns.Contains) &&
                    line.Y < cursor - 0.5D && line.Y > rowY + 1.5D && !string.IsNullOrWhiteSpace(line.Text));
                if (interrupted) break;
                TextLayoutEngine.TextLine[] baseline = below.Where(line => Math.Abs(line.Y - rowY) <= 1.5D).ToArray();
                // Text left of the table ends it. Text can run past its right edge only as a longer last cell of a row.
                if (baseline.Any(line => line.XStart < left)) break;
                TextLayoutEngine.TextLine? row = baseline.Length == 1 ? baseline[0] : TryCombineSameBaselineLines(baseline.ToList());
                if (row is null) break;
                if (row.XEnd > right && !StartsWithTableColumns(table, lines, row)) break;
                // A list or a heading under the table is the next block, not a row.
                if (ContentStructureExtractor.IsListItemText(row.Text.Trim())) break;
                if (row.Spans.Any(span => span.FontSize > fontSize * 1.15D)) break;
                // An emphasized row under plain rows starts the next table.
                if (lines.Count > 0 && HasEmphasizedText(row) && !HasEmphasizedText(lines[lines.Count - 1])) break;
                string[]? cells = SplitIntoTableColumns(table, row);
                if (cells is null) break;
                int filled = cells.Count(static cell => !string.IsNullOrWhiteSpace(cell));
                if (!AlignsWithTableColumns(table, lines, row, fontSize)) break;
                if (table.Rows.Count > 0 && cells.SequenceEqual(table.Rows[0], StringComparer.Ordinal)) break;
                // A line that leaves the first column empty continues a longer cell, unless it ends in a figure or is a full row pitch down.
                bool continuation = cursor - rowY <= lineGap ||
                    string.IsNullOrWhiteSpace(cells[0]) && cursor - rowY <= Math.Min(fontSize * 1.6D, tablePitch * 0.9D) &&
                    !IsSparseFigureRow(cells, cursor - rowY, pitch);
                if (continuation) {
                    string[] previous = table.Rows[table.Rows.Count - 1];
                    for (int column = 0; column < cells.Length && column < previous.Length; column++) {
                        if (string.IsNullOrWhiteSpace(cells[column])) continue;
                        previous[column] = string.IsNullOrWhiteSpace(previous[column]) ? cells[column] : previous[column] + " " + cells[column];
                    }
                } else {
                    // A row with a single filled cell is more often a label or note below the table than data,
                    // unless it is a figure in a later column one row pitch down, such as a total.
                    if (filled < 2 && !IsSparseFigureRow(cells, cursor - rowY, pitch)) break;
                    table.MutableRows.Add(cells);
                }
                if (row.XEnd > right) {
                    table.Columns[table.Columns.Count - 1].To = row.XEnd;
                    table.Columns[table.Columns.Count - 1].VisualBounds = null;
                    right = row.XEnd + Math.Max(24D, fontSize * 2D);
                }
                foreach (TextLayoutEngine.TextLine line in baseline) {
                    owned.Add(line);
                    consumed.Add(line);
                }
                if (continuation && lines.Count > 0) {
                    // Keep one source line per row: consumers map a source line index to its row.
                    TextLayoutEngine.TextLine previousLine = lines[lines.Count - 1];
                    lines[lines.Count - 1] = new TextLayoutEngine.TextLine(
                        previousLine.Y,
                        Math.Min(previousLine.XStart, row.XStart),
                        Math.Max(previousLine.XEnd, row.XEnd),
                        previousLine.Text + " " + row.Text,
                        previousLine.Spans.Concat(row.Spans).ToList(),
                        previousLine.ReadingDirection);
                } else {
                    lines.Add(row);
                }
                table.SourceRuns = table.SourceRuns.Concat(row.Spans).Distinct().ToArray();
                table.YBottom = Math.Min(table.YBottom, rowY);
                cursor = rowY;
                added++;
            }
            if (added == 0) continue;
            table.SourceLines = lines;
            table.VisualBounds = null;
            var absorbedLines = new HashSet<TextLayoutEngine.TextLine>(lines.Concat(consumed));
            foreach (PdfStructuredTable other in tables) {
                if (!ReferenceEquals(other, table) && other.SourceLines.Count > 0 && other.SourceLines.All(absorbedLines.Contains)) {
                    absorbedTables.Add(other);
                }
            }
        }
        tables.RemoveAll(absorbedTables.Contains);
    }

    private static bool IsSparseFigureRow(string[] cells, double gap, double pitch) {
        int column = Array.FindLastIndex(cells, static cell => !string.IsNullOrWhiteSpace(cell));
        return column > 0 && gap <= pitch * 1.25D && IsTabularValue(cells[column]);
    }

    /// <summary>
    /// A new or continued row must start its cells where the table's rows already start (left-aligned) or end
    /// them where the rows end (right-aligned); a line that drifts between those edges is not part of the grid.
    /// </summary>
    private static bool AlignsWithTableColumns(PdfStructuredTable table, IReadOnlyList<TextLayoutEngine.TextLine> rows,
        TextLayoutEngine.TextLine candidate, double fontSize) {
        double tolerance = Math.Max(2.5D, fontSize * 0.3D);
        for (int column = 0; column < table.Columns.Count; column++) {
            double from = column == 0 ? double.MinValue : table.Columns[column].From;
            double to = column + 1 == table.Columns.Count ? double.MaxValue : table.Columns[column].To;
            PdfTextSpan[] spans = candidate.Spans.Where(span => span.X >= from && span.X < to).ToArray();
            if (spans.Length == 0) continue;
            double start = spans.Min(static span => span.X);
            double end = spans.Max(static span => span.X + Math.Max(0D, span.Advance));
            var starts = new List<double>();
            var ends = new List<double>();
            foreach (TextLayoutEngine.TextLine row in rows) {
                PdfTextSpan[] existing = row.Spans.Where(span => span.X >= from && span.X < to).ToArray();
                if (existing.Length == 0) continue;
                starts.Add(existing.Min(static span => span.X));
                ends.Add(existing.Max(static span => span.X + Math.Max(0D, span.Advance)));
            }
            if (starts.Count == 0) continue;
            bool leftAligned = starts.Any(value => Math.Abs(value - start) <= tolerance);
            bool rightAligned = ends.Any(value => Math.Abs(value - end) <= tolerance);
            bool centered = starts.Where((value, index) => Math.Abs(value + ends[index] - start - end) <= tolerance).Any();
            if (!leftAligned && !rightAligned && !centered) return false;
        }
        return true;
    }

    /// <summary>Whether a line fills every column of the table with text that starts where most rows start theirs.</summary>
    private static bool StartsWithTableColumns(PdfStructuredTable table, List<TextLayoutEngine.TextLine> rows,
        TextLayoutEngine.TextLine candidate) {
        for (int column = 0; column < table.Columns.Count; column++) {
            double from = column == 0 ? double.MinValue : table.Columns[column].From;
            double to = column + 1 == table.Columns.Count ? double.MaxValue : table.Columns[column].To;
            double? start = FirstStart(candidate, from, to);
            if (!start.HasValue) return false;
            // Only the last column has to begin at one position; labels before it can be centred.
            if (column + 1 < table.Columns.Count) continue;
            int aligned = rows.Count(row => FirstStart(row, from, to) is double other && Math.Abs(other - start.Value) <= 1D);
            if (aligned * 2 < rows.Count) return false;
        }
        return true;

        static double? FirstStart(TextLayoutEngine.TextLine line, double from, double to) {
            double start = double.PositiveInfinity;
            foreach (PdfTextSpan span in line.Spans) {
                if (span.X >= from && span.X < to && !string.IsNullOrWhiteSpace(span.Text)) start = Math.Min(start, span.X);
            }
            return double.IsPositiveInfinity(start) ? null : start;
        }
    }

    /// <summary>Splits a line at the table's column boundaries, or returns null when a span straddles one.</summary>
    private static string[]? SplitIntoTableColumns(PdfStructuredTable table, TextLayoutEngine.TextLine line) {
        int[] spanColumns = System.Buffers.ArrayPool<int>.Shared.Rent(Math.Max(1, line.Spans.Count));
        try {
            for (int spanIndex = 0; spanIndex < line.Spans.Count; spanIndex++) {
                PdfTextSpan span = line.Spans[spanIndex];
                int column = 0;
                while (column + 1 < table.Columns.Count && span.X >= table.Columns[column].To) column++;
                double end = span.X + Math.Max(0D, span.Advance);
                // Measured advances overshoot slightly; only a clear crossing (a paragraph line) is a straddle.
                if (column + 1 < table.Columns.Count && end > table.Columns[column + 1].From + Math.Max(12D, span.FontSize * 1.5D) && !string.IsNullOrWhiteSpace(span.Text)) return null;
                spanColumns[spanIndex] = column;
            }
            var cells = new string[table.Columns.Count];
            var fragment = new List<PdfTextSpan>(line.Spans.Count);
            for (int column = 0; column < cells.Length; column++) {
                fragment.Clear();
                for (int spanIndex = 0; spanIndex < line.Spans.Count; spanIndex++) {
                    if (spanColumns[spanIndex] == column) fragment.Add(line.Spans[spanIndex]);
                }
                cells[column] = ComposeCell(fragment, line.ReadingDirection);
            }
            return cells;
        } finally {
            System.Buffers.ArrayPool<int>.Shared.Return(spanColumns);
        }
    }

    /// <summary>
    /// Splits a column at a whitespace channel that runs through every row. Right-aligned figures end close to the
    /// next left-aligned column (themed tables pad cells, not gaps), so the gap between them can be narrower than
    /// the generic cell-gap threshold, yet it sits at the same position on every row.
    /// </summary>
    internal static void SplitColumnsAtAlignedChannels(List<PdfStructuredTable> tables, Action? cancellationCheck) {
        foreach (PdfStructuredTable table in tables) {
            cancellationCheck?.Invoke();
            if (string.Equals(table.Kind, "leaders", StringComparison.Ordinal) || table.Columns.Count == 0 ||
                table.SourceLines.Count < 3 || table.Rows.Count != table.SourceLines.Count) continue;
            for (int column = 0; column < table.Columns.Count && table.Columns.Count < MaximumPositionedRecoveryColumns; column++) {
                double? split = FindAlignedChannel(table, column);
                if (!split.HasValue) continue;
                PdfStructuredTableColumn source = table.Columns[column];
                table.MutableColumns.Insert(column + 1, new PdfStructuredTableColumn { From = split.Value, To = source.To });
                source.To = split.Value;
                source.VisualBounds = null;
                for (int row = 0; row < table.Rows.Count; row++) {
                    string[]? cells = SplitIntoTableColumns(table, table.SourceLines[row]);
                    table.MutableRows[row] = cells ?? InsertEmptyCell(table.MutableRows[row], column + 1);
                }
                column++;
            }
        }
    }

    private static string[] InsertEmptyCell(string[] row, int index) {
        var cells = row.ToList();
        cells.Insert(Math.Min(index, cells.Count), string.Empty);
        return cells.ToArray();
    }

    private static bool HasSpanStartingIn(TextLayoutEngine.TextLine line, double from, double to) {
        for (int index = 0; index < line.Spans.Count; index++) {
            PdfTextSpan span = line.Spans[index];
            if (span.X >= from && span.X < to && !string.IsNullOrWhiteSpace(span.Text)) return true;
        }
        return false;
    }

    private static double? FindAlignedChannel(PdfStructuredTable table, int column) {
        double from = table.Columns[column].From, to = table.Columns[column].To;
        // Start with the whole column as free and remove every span extent row by row.
        var free = new List<(double Start, double End)> { (from, to) };
        var next = new List<(double Start, double End)>();
        int rowsWithText = 0;
        double fontSize = 10D;
        foreach (TextLayoutEngine.TextLine line in table.SourceLines) {
            var lineFontSize = new PdfDoubleAggregate();
            for (int index = 0; index < line.Spans.Count; index++) {
                PdfTextSpan span = line.Spans[index];
                if (span.X >= from - 0.5D && span.X < to && !string.IsNullOrWhiteSpace(span.Text)) lineFontSize.Add(span.FontSize);
            }
            if (lineFontSize.Count == 0) continue;
            rowsWithText++;
            fontSize = Math.Max(fontSize, lineFontSize.Maximum);
            for (int index = 0; index < line.Spans.Count; index++) {
                PdfTextSpan span = line.Spans[index];
                // The spaces producers write between cells leave the channel as free as no text does.
                if (!(span.X >= from - 0.5D && span.X < to) || string.IsNullOrWhiteSpace(span.Text)) continue;
                double start = span.X, end = span.X + Math.Max(0D, span.Advance);
                next.Clear();
                foreach ((double freeStart, double freeEnd) in free) {
                    if (end <= freeStart || start >= freeEnd) { next.Add((freeStart, freeEnd)); continue; }
                    if (start > freeStart) next.Add((freeStart, start));
                    if (end < freeEnd) next.Add((end, freeEnd));
                }
                (free, next) = (next, free);
            }
        }
        if (rowsWithText < 3) return null;
        double minimum = Math.Max(6D, fontSize * 0.6D);
        // Widest gaps first; equal widths keep their left-to-right order.
        PdfStableSort.Sort(free, static (first, second) => (second.End - second.Start).CompareTo(first.End - first.Start));
        foreach ((double start, double end) in free) {
            if (end - start < minimum || start <= from + 0.5D || end >= to - 0.5D) continue;
            double split = (start + end) / 2D;
            int left = 0, right = 0;
            foreach (TextLayoutEngine.TextLine line in table.SourceLines) {
                if (HasSpanStartingIn(line, from - 0.5D, split)) left++;
                if (HasSpanStartingIn(line, split, to)) right++;
            }
            // Both sides must carry content on most rows; otherwise this is ragged text, not two columns.
            if (left * 10 >= rowsWithText * 8 && right * 10 >= rowsWithText * 8) return split;
        }
        return null;
    }

    private static bool LooksLikeHeaderLabels(string[] cells) {
        int letters = 0;
        foreach (string raw in cells) {
            string cell = raw?.Trim() ?? string.Empty;
            if (cell.Length == 0) continue;
            if (PdfUnicodeScalarAnalysis.ContainsLetter(cell)) {
                // A label is not a value: no amounts, percentages or dates.
                if (PdfLogicalTableAnalysis.TryParseNumericValue(cell, System.Globalization.CultureInfo.InvariantCulture, out _)) return false;
                letters++;
                continue;
            }
            if (!(cell.Length <= 2 && cell.All(static ch => char.IsSymbol(ch) || char.IsPunctuation(ch)))) return false;
        }
        return letters > 0;
    }

    private static bool CanMergeStackedPieces(
        PdfStructuredTable upper,
        PdfStructuredTable lower,
        IReadOnlyList<TextLayoutEngine.TextLine> pageLines,
        out List<TextLayoutEngine.TextLine> between,
        Action<long>? consumeWork) {
        between = new List<TextLayoutEngine.TextLine>();
        if (string.Equals(upper.Kind, "leaders", StringComparison.Ordinal) ||
            string.Equals(lower.Kind, "leaders", StringComparison.Ordinal)) return false;
        if (upper.Columns.Count < 2 || upper.Columns.Count != lower.Columns.Count) return false;
        if (upper.SourceLines.Count == 0 || lower.SourceLines.Count == 0) return false;
        if (lower.YTop > upper.YBottom) return false;

        bool agree = true;
        // Internal column boundaries agree within a fraction of the narrower neighbouring column.
        for (int column = 0; column + 1 < upper.Columns.Count; column++) {
            double width = Math.Min(
                Math.Min(upper.Columns[column].To - upper.Columns[column].From, upper.Columns[column + 1].To - upper.Columns[column + 1].From),
                Math.Min(lower.Columns[column].To - lower.Columns[column].From, lower.Columns[column + 1].To - lower.Columns[column + 1].From));
            double tolerance = Math.Max(6D, Math.Max(0D, width) * 0.35D);
            agree &= Math.Abs(upper.Columns[column].To - lower.Columns[column].To) <= tolerance;
        }
        // Labels of other lengths move the boundary beside them; the space the columns share tells they are the same.
        if (!agree && (upper.Columns.Count < 4 || FindSharedBoundaries(upper, lower) is null)) return false;

        double pitch = EstimateRowPitch(upper, lower);
        double gap = upper.YBottom - lower.YTop;
        if (gap > pitch * MaximumLinesBetweenPieces * 1.8D) return false;

        // Text between the pieces (a heading, a margin note) separates two tables unless it is the label of a section or
        // a row of the same columns, and a piece that starts by repeating the upper piece's first row is a new table with
        // its own header.
        var owned = new HashSet<TextLayoutEngine.TextLine>(upper.SourceLines.Concat(lower.SourceLines));
        for (int index = 0; index < pageLines.Count; index++) {
            TextLayoutEngine.TextLine line = pageLines[index];
            if (owned.Contains(line)) continue;
            if (line.Y >= upper.YBottom - 0.5D || line.Y <= lower.YTop + 0.5D) continue;
            if (string.IsNullOrWhiteSpace(line.Text)) continue;
            between.Add(line);
        }
        if (between.Count == 0 ? gap > pitch * 3.5D : !FitsBetweenPieces(upper, lower, between, pitch, consumeWork)) return false;
        if (upper.Rows.Count > 0 && lower.Rows.Count > 0 && upper.Rows[0].SequenceEqual(lower.Rows[0], StringComparer.Ordinal)) return false;
        // An emphasized first row under plain rows is the header of the next table.
        TextLayoutEngine.TextLine lowerFirst = lower.SourceLines.OrderByDescending(static line => line.Y).First();
        TextLayoutEngine.TextLine upperLast = upper.SourceLines.OrderBy(static line => line.Y).First();
        if (HasEmphasizedText(lowerFirst) && !HasEmphasizedText(upperLast)) return false;
        return true;
    }

    private const int MaximumLinesBetweenPieces = 60;
    private const int MaximumLabelsBetweenRows = 3;

    /// <summary>
    /// The middle of the space that parts each two neighbouring columns in both pieces, or null when text of one piece
    /// stands where the other parts its columns.
    /// </summary>
    private static double[]? FindSharedBoundaries(PdfStructuredTable upper, PdfStructuredTable lower) {
        int count = upper.Columns.Count;
        var starts = new double[count];
        var ends = new double[count];
        for (int column = 0; column < count; column++) { starts[column] = double.MaxValue; ends[column] = double.MinValue; }
        if (!Measure(upper) || !Measure(lower)) return null;
        var boundaries = new double[count - 1];
        for (int column = 0; column + 1 < count; column++) {
            if (ends[column] == double.MinValue || starts[column + 1] == double.MaxValue || ends[column] >= starts[column + 1]) return null;
            boundaries[column] = (ends[column] + starts[column + 1]) / 2D;
        }
        return boundaries;

        bool Measure(PdfStructuredTable table) {
            foreach (TextLayoutEngine.TextLine line in table.SourceLines) {
                foreach (PdfTextSpan span in line.Spans) {
                    if (string.IsNullOrWhiteSpace(span.Text)) continue;
                    double end = span.X + Math.Max(0D, span.Advance);
                    int column = 0;
                    while (column + 1 < count && span.X >= table.Columns[column].To) column++;
                    if (column + 1 < count && end > table.Columns[column].To + 0.5D) return false;
                    starts[column] = Math.Min(starts[column], span.X);
                    ends[column] = Math.Max(ends[column], end);
                }
            }
            return true;
        }
    }

    /// <summary>
    /// Whether the lines between two pieces of the same columns belong to one table with them: each stands a row below
    /// the last and is either a label that keeps to the first column or a row whose cells line up with those above.
    /// Sorts the lines from the top down and joins the parts of one baseline.
    /// </summary>
    private static bool FitsBetweenPieces(PdfStructuredTable upper, PdfStructuredTable lower, List<TextLayoutEngine.TextLine> between,
        double pitch, Action<long>? consumeWork) {
        if (upper.Columns.Count < 3) return false;
        consumeWork?.Invoke(between.Count);
        PdfStableSort.Sort(between, static (first, second) => second.Y.CompareTo(first.Y));
        for (int index = 0; index < between.Count; index++) {
            int end = index + 1;
            while (end < between.Count && between[index].Y - between[end].Y <= 1.5D) end++;
            if (end == index + 1) continue;
            if (TryCombineSameBaselineLines(between.GetRange(index, end - index)) is not { } joined) return false;
            between[index] = joined;
            between.RemoveRange(index + 1, end - index - 1);
        }
        if (between.Count > MaximumLinesBetweenPieces) return false;
        double fontSize = upper.SourceLines.SelectMany(static line => line.Spans).Select(static span => span.FontSize).DefaultIfEmpty(10D).Max();
        double maximumGap = Math.Max(pitch, fontSize * 1.2D) * 1.8D, y = upper.YBottom;
        var rows = upper.SourceLines.Concat(lower.SourceLines).ToList();
        int labels = 0;
        foreach (TextLayoutEngine.TextLine line in between) {
            consumeWork?.Invoke(rows.Count);
            if (y - line.Y > maximumGap || line.XStart < Math.Min(upper.Columns[0].From, lower.Columns[0].From) - fontSize ||
                line.Spans.Any(span => span.FontSize > fontSize * 1.15D)) return false;
            y = line.Y;
            if (line.XEnd <= upper.Columns[0].To && line.XEnd <= lower.Columns[0].To) {
                if (++labels > MaximumLabelsBetweenRows) return false;
                continue;
            }
            labels = 0;
            if (SplitIntoTableColumns(upper, line) is not { } cells || cells.Count(static cell => !string.IsNullOrWhiteSpace(cell)) < 2 ||
                !AlignsWithTableColumns(upper, rows, line, fontSize)) return false;
        }
        return y - lower.YTop <= maximumGap;
    }

    private static void AddRowsBetween(PdfStructuredTable table, List<TextLayoutEngine.TextLine> between) {
        double lineGap = EstimateRowPitch(table, table) * 0.9D;
        foreach (TextLayoutEngine.TextLine line in between) {
            string[]? cells = SplitIntoTableColumns(table, line);
            if (cells is null) {
                cells = new string[table.Columns.Count];
                for (int column = 0; column < cells.Length; column++) cells[column] = column == 0 ? line.Text.Trim() : string.Empty;
            }
            TextLayoutEngine.TextLine previous = table.SourceLines[table.SourceLines.Count - 1];
            string[] above = table.Rows[table.Rows.Count - 1];
            // The second line of a long label stands closer to it than the next row does.
            bool continues = previous.Y - line.Y < lineGap && cells.Skip(1).All(string.IsNullOrWhiteSpace) &&
                above.Skip(1).Any(static cell => !string.IsNullOrWhiteSpace(cell)) && HasEmphasizedText(line) == HasEmphasizedText(previous);
            if (continues) {
                above[0] = above[0].Length == 0 ? cells[0] : above[0] + " " + cells[0];
                table.SourceLines = table.SourceLines.Take(table.SourceLines.Count - 1).Append(new TextLayoutEngine.TextLine(previous.Y,
                    Math.Min(previous.XStart, line.XStart), Math.Max(previous.XEnd, line.XEnd), previous.Text + " " + line.Text,
                    previous.Spans.Concat(line.Spans).ToList(), previous.ReadingDirection)).ToList();
            } else {
                table.MutableRows.Add(cells);
                table.SourceLines = table.SourceLines.Append(line).ToList();
            }
            table.SourceRuns = table.SourceRuns.Concat(line.Spans).Distinct().ToArray();
            table.YBottom = line.Y;
        }
    }

    private static double EstimateRowPitch(PdfStructuredTable upper, PdfStructuredTable lower) {
        var gaps = new List<double>(upper.SourceLines.Count + lower.SourceLines.Count);
        AddBaselineGaps(upper, gaps);
        AddBaselineGaps(lower, gaps);
        if (gaps.Count == 0) {
            var fontSizes = new PdfDoubleAggregate();
            AddFontSizes(upper, ref fontSizes);
            AddFontSizes(lower, ref fontSizes);
            double fontSize = fontSizes.Count == 0 ? 10D : fontSizes.Maximum;
            return Math.Max(8D, fontSize * 2D);
        }
        gaps.Sort();
        return gaps[gaps.Count / 2];

        static void AddBaselineGaps(PdfStructuredTable table, List<double> gaps) {
            // Distinct baselines from the top down.
            var ys = new double[table.SourceLines.Count];
            for (int index = 0; index < ys.Length; index++) ys[index] = table.SourceLines[index].Y;
            Array.Sort(ys);
            double previous = 0D;
            bool hasPrevious = false;
            for (int index = ys.Length - 1; index >= 0; index--) {
                double y = ys[index];
                if (hasPrevious && y.Equals(previous)) continue;
                if (hasPrevious) {
                    double gap = previous - y;
                    if (gap > 0.5D) gaps.Add(gap);
                }
                previous = y;
                hasPrevious = true;
            }
        }

        static void AddFontSizes(PdfStructuredTable table, ref PdfDoubleAggregate fontSizes) {
            foreach (TextLayoutEngine.TextLine line in table.SourceLines) {
                for (int index = 0; index < line.Spans.Count; index++) fontSizes.Add(line.Spans[index].FontSize);
            }
        }
    }
}
