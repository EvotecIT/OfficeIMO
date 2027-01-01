using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

public static partial class PdfPowerPointConverterExtensions {
    /// <summary>The lines of a page that its tables hold, so that no word gets lost or is written twice.</summary>
    private sealed class TableLines {
        private readonly HashSet<PdfCore.PdfLogicalTextBlock> _lines = new();
        private readonly HashSet<PdfCore.PdfTextSpan> _spans = new();

        /// <summary>Lines of tables that a slide can't hold as a table; each stands where the page has it.</summary>
        internal HashSet<PdfCore.PdfLogicalTextBlock> Loose { get; } = new();

        internal int LooseTables { get; private set; }

        internal void Add(IEnumerable<PdfCore.PdfLogicalTextBlock> lines) {
            foreach (PdfCore.PdfLogicalTextBlock line in lines) {
                _lines.Add(line);
                _spans.UnionWith(line.Spans.Where(static span => !string.IsNullOrWhiteSpace(span.Text)));
            }
        }

        internal void Release(IEnumerable<PdfCore.PdfLogicalTextBlock> lines) {
            Loose.UnionWith(lines);
            LooseTables++;
        }

        internal bool Holds(PdfCore.PdfLogicalTextBlock line) => _lines.Contains(line) || line.Spans.Any(_spans.Contains);
    }

    /// <summary>A table on a slide with the lines of the page that it holds, and the share of their size that its letters have.</summary>
    private sealed record NativeTable(PptCore.PowerPointTable Table, IReadOnlyList<PdfCore.PdfLogicalTextBlock> Lines, double Shrink, double Room);

    /// <summary>
    /// Finds the lines whose text the cells of a table hold. Returns false when lines and cells differ, or when a row or
    /// a column of the table is several of them on the page.
    /// </summary>
    private static bool TryReadTableLines(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalTable table, out List<PdfCore.PdfLogicalTextBlock> lines) {
        lines = page.TextBlocks.Where(line => IsTextInsideTableBounds(line, page, table)).ToList();
        if (table.Columns.Count == 0 || table.Rows.Count == 0) return false;
        Dictionary<char, int> missing = CountLetters(table.Rows.SelectMany(static row => row), 1, new Dictionary<char, int>());
        var words = new HashSet<string>(table.Rows.SelectMany(static row => row).SelectMany(SplitWords), StringComparer.Ordinal);
        CountLetters(lines.Select(static line => line.Text), -1, missing);
        if (missing.Values.Any(static count => count < 0)) {
            // A line that the table doesn't hold stays a line of its own.
            foreach (PdfCore.PdfLogicalTextBlock line in lines.Where(line => !SplitWords(line.Text).Any(words.Contains)).ToArray()) {
                lines.Remove(line);
                CountLetters(new[] { line.Text }, 1, missing);
            }
        }
        if (missing.Values.Any(static count => count > 0) && lines.Count > 0) {
            // The first and the last row can reach past the edges that the reader found.
            (double left, double bottom, double right, double top) = table.GetUserBounds(page);
            double reach = lines.Max(static line => line.FontSize) * 2D;
            foreach (PdfCore.PdfLogicalTextBlock line in page.TextBlocks) {
                if (lines.Contains(line) || line.BaselineY < bottom - reach || line.BaselineY > top + reach || line.XEnd < left || line.XStart > right) continue;
                Dictionary<char, int> own = CountLetters(new[] { line.Text }, 1, new Dictionary<char, int>());
                if (own.Count == 0 || own.Any(letter => !missing.TryGetValue(letter.Key, out int count) || count < letter.Value)) continue;
                lines.Add(line);
                CountLetters(new[] { line.Text }, -1, missing);
            }
        }
        if (missing.Values.Any(static count => count != 0)) return false;
        // Tags say which cell a text belongs to; elsewhere the reader has to guess it from gaps.
        return string.Equals(table.DetectionKind, "tagged-structure", StringComparison.Ordinal) || !HoldsSeveralCellsInOne(page, table, lines);
    }

    private static Dictionary<char, int> CountLetters(IEnumerable<string> texts, int step, Dictionary<char, int> counts) {
        foreach (char letter in texts.SelectMany(static text => text)) {
            // Joining the lines of a cell removes the hyphens of divided words.
            if (char.IsWhiteSpace(letter) || letter is '-' or '\u00AD' or '\u2010') continue;
            counts[letter] = (counts.TryGetValue(letter, out int count) ? count : 0) + step;
        }
        return counts;
    }

    private static string[] SplitWords(string text) => text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);

    private static bool HoldsSeveralCellsInOne(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalTable table, List<PdfCore.PdfLogicalTextBlock> lines) {
        if (page.RotationDegrees != 0 || table.CoordinateSpace != PdfCore.PdfTableCoordinateSpace.PdfUserSpace || table.Layout is not { } layout) return false;
        PdfCore.PdfLogicalTextBlock[] pieces = lines.SelectMany(line => page.SplitAtWideGaps(line, 1D)).ToArray();
        // Several figures side by side in one cell.
        int crowded = pieces.GroupBy(piece => (Math.Round(piece.BaselineY), FindTableColumn(table, piece))).Where(static cell => cell.Count() > 1)
            .Select(static cell => cell.Key.Item1).Distinct().Count();
        if (crowded >= 2 && crowded * 3 >= table.Rows.Count) return true;

        double[] rights = Enumerable.Range(0, table.Columns.Count)
            .Select(column => pieces.Where(piece => FindTableColumn(table, piece) == column).Select(static piece => piece.XEnd).DefaultIfEmpty(0D).Max()).ToArray();
        for (int row = 0; row < table.Rows.Count; row++) {
            // A cell with lines on all sides holds what stands in it.
            int[] open = Enumerable.Range(0, table.Columns.Count).Where(column => layout.GetBorders(row, column) is var borders &&
                !(borders.Left.IsDrawn && borders.Top.IsDrawn && borders.Right.IsDrawn && borders.Bottom.IsDrawn)).ToArray();
            PdfCore.PdfLogicalTableCellText[] texts = open.Select(column => layout.GetText(row, column)).Where(static text => text.HasValue).Select(static text => text!.Value).ToArray();
            var rowLines = new HashSet<double>(texts.Select(static text => Math.Round(text.FirstLine)));
            // Several rows in one: columns with as many lines as each other, or lines that end where nothing makes them end.
            if (texts.Where(static text => text.Lines >= 3).GroupBy(static text => (text.Lines, Math.Round(text.FirstLine), Math.Round(text.LastLine)))
                .Any(static group => group.Count() >= 3)) return true;
            int stacked = 0;
            foreach (int column in open) {
                PdfCore.PdfLogicalTextBlock[] cell = FindCellLines(table, layout, pieces, row, column);
                // The text of an empty cell went to its neighbour.
                if (string.IsNullOrWhiteSpace(table.Rows[row][column]) && pieces.Any(piece => rowLines.Contains(Math.Round(piece.BaselineY)) &&
                    piece.XStart >= table.Columns[column].From - 1D && piece.XEnd <= table.Columns[column].To + 1D)) return true;
                int free = Enumerable.Range(1, Math.Max(0, cell.Length - 1)).Count(index => EndsEarly(cell[index - 1], cell[index], rights[column]));
                if (free > 0 && free * 2 >= cell.Length - 1) stacked++;
            }
            if (stacked >= 2) return true;
        }
        return false;
    }

    private static int FindTableColumn(PdfCore.PdfLogicalTable table, PdfCore.PdfLogicalTextBlock piece) {
        double centre = (piece.XStart + piece.XEnd) / 2D;
        int best = 0;
        for (int column = 0; column < table.Columns.Count; column++) {
            if (centre >= table.Columns[column].From) best = column;
        }
        return best;
    }

    /// <summary>The lines of a cell from top to bottom.</summary>
    private static PdfCore.PdfLogicalTextBlock[] FindCellLines(PdfCore.PdfLogicalTable table, PdfCore.PdfLogicalTableLayout layout, PdfCore.PdfLogicalTextBlock[] pieces, int row, int column) =>
        layout.GetText(row, column) is not { } text ? Array.Empty<PdfCore.PdfLogicalTextBlock>() : pieces.Where(piece =>
                piece.BaselineY <= text.FirstLine + 0.5D && piece.BaselineY >= text.LastLine - 0.5D &&
                (piece.XStart + piece.XEnd) / 2D >= text.Left - 0.5D && (piece.XStart + piece.XEnd) / 2D <= text.Right + 0.5D && FindTableColumn(table, piece) == column)
            .OrderByDescending(static piece => piece.BaselineY).ThenBy(static piece => piece.XStart).ToArray();

    /// <summary>Whether a line ends although the first word of the next one would still have fitted.</summary>
    private static bool EndsEarly(PdfCore.PdfLogicalTextBlock line, PdfCore.PdfLogicalTextBlock next, double right) {
        string text = next.Text.Trim();
        int word = text.IndexOf(' ');
        double width = (next.XEnd - next.XStart) * (word < 0 ? 1D : word / (double)text.Length);
        // Lines that start apart from each other are centred, so both sides have the room.
        double room = right - Math.Min(line.XStart, next.XStart) - (line.XEnd - line.XStart);
        return line.NextLine == PdfCore.PdfLineJoin.Space && room > width + line.FontSize * 0.35D;
    }

    /// <summary>Whether the lines of a cell stand in its middle, with more room at both sides than a cell keeps free anyway.</summary>
    private static bool StandsInMiddle(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalTextBlock[] lines, EditablePagePlacement placement, double start, double width) {
        if (lines.Length == 0) return false;
        double widest = 0D, size = lines[0].FontSize * placement.Scale;
        foreach (PdfCore.PdfLogicalTextBlock line in lines) {
            PdfCore.PdfVisualBounds visual = page.TransformBoundsToVisual(line.XStart, line.BaselineY, line.XEnd, line.BaselineY + 1D);
            double left = placement.MapX(visual.Left) - start, right = start + width - placement.MapX(visual.Right);
            if (Math.Abs(left - right) > Math.Max(2D, size * 0.3D)) return false;
            widest = Math.Max(widest, Math.Min(left, right));
        }
        return widest > size + EditableCellHorizontalPaddingPoints;
    }

    /// <summary>
    /// Gives the cells the lines, links and mixed styles of the page. The reader joins the lines of a cell to one text
    /// with one style, although an address or a list of dates has a line for each entry.
    /// </summary>
    private static void ApplySourceCellText(
        PptCore.PowerPointTable target,
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfLogicalTable table,
        IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines,
        EditablePagePlacement placement,
        double scale,
        SlideLinks links,
        CancellationToken cancellationToken) {
        if (page.RotationDegrees != 0 || table.CoordinateSpace != PdfCore.PdfTableCoordinateSpace.PdfUserSpace || table.Layout is not { } layout ||
            target.RowCount != table.Rows.Count || target.ColumnCount != table.Columns.Count) return;
        PdfCore.PdfLogicalTextBlock[] pieces = lines.SelectMany(line => page.SplitAtWideGaps(line, 1D)).ToArray();
        for (int column = 0; column < target.ColumnCount; column++) {
            double right = pieces.Where(piece => FindTableColumn(table, piece) == column).Select(static piece => piece.XEnd).DefaultIfEmpty(0D).Max();
            PdfCore.PdfLogicalTextBlock[][] cells = Enumerable.Range(0, target.RowCount).Select(row => FindCellLines(table, layout, pieces, row, column)).ToArray();
            double start = target.Left.ToPoints() + Enumerable.Range(0, column).Sum(index => target.GetColumnWidth(index).ToPoints()), width = target.GetColumnWidth(column).ToPoints();
            bool[] centred = cells.Select((cell, row) => target.GetCell(row, column).ColumnSpan <= 1 && StandsInMiddle(page, cell, placement, start, width)).ToArray();
            bool allCentred = cells.Zip(centred, static (cell, middle) => cell.Length == 0 || middle).All(static middle => middle);
            for (int row = 0; row < target.RowCount; row++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfCore.PdfLogicalTextBlock[] source = cells[row];
                PptCore.PowerPointTableCell cell = target.GetCell(row, column);
                if (source.Length == 0 || NormalizeCellText(string.Concat(source.Select(static line => line.Text))) != NormalizeCellText(cell.Text)) continue;
                // Figures stand at the right unless the page centres the whole column.
                if (centred[row] && (cell.HorizontalAlignment == null || allCentred)) cell.HorizontalAlignment = OfficeAlignment.Center;
                double free = (width - cell.PaddingLeft.GetValueOrDefault().ToPoints() - cell.PaddingRight.GetValueOrDefault().ToPoints()) / placement.Scale;
                var breaks = new HashSet<PdfCore.PdfLogicalTextBlock>(Enumerable.Range(1, source.Length - 1)
                    .Where(index => EndsEarly(source[index - 1], source[index], centred[row] ? Math.Min(source[index - 1].XStart, source[index].XStart) + free : right)).Select(index => source[index - 1]));
                List<PdfCore.PdfLogicalInlineSegment> segments = PdfCore.PdfLogicalInlineText.Segment(source, page.Links, keepsApart: links.DrawnLinesDiffer, getRuns: links.GetRuns);
                if (breaks.Count == 0 && segments.Count == 1 && segments[0].Link == null && !links.IsDecorated(segments[0].Run)) continue;
                OfficeAlignment? alignment = cell.HorizontalAlignment;
                WriteLines(cell.Paragraphs[0], source, breaks, page, 0, source[0].FontSize, scale, links);
                cell.HorizontalAlignment = alignment;
            }
        }
    }

    /// <summary>
    /// Gives a table the height that it has on the page, with slightly smaller letters if need be, or at least one that
    /// ends before <paramref name="room"/> does.
    /// </summary>
    private static bool FitTable(PptCore.PowerPointTable table, double height, double room, out double shrink) {
        double size = table.GetCell(0, 0).FontSize?.ToPoints() ?? 0D;
        double[] shares = { 1D, 0.95D, 0.9D, 0.85D, 0.8D };
        double[] heights = new double[shares.Length];
        for (int index = 0; index < shares.Length; index++) {
            if (index > 0) SetSize(shares[index]);
            heights[index] = PptCore.PowerPointSlideImageRenderer.MeasureShownTableHeight(table);
            if (heights[index] <= height) {
                shrink = shares[index];
                return true;
            }
        }
        int fitting = Array.FindIndex(heights, shown => shown <= room);
        shrink = fitting < 0 ? 1D : shares[fitting];
        SetSize(shrink);
        return fitting >= 0;

        void SetSize(double share) {
            for (int row = 0; row < table.RowCount; row++) {
                for (int column = 0; column < table.ColumnCount; column++) table.GetCell(row, column).FontSize = OfficeLength.Points(Math.Max(1D, Math.Round(size * share, 1)));
            }
        }
    }

    /// <summary>Makes the letters of a table smaller while the lines given back to its cells take more room than there is.</summary>
    private static void ShrinkTableToRoom(PptCore.PowerPointTable table, double room) {
        for (int step = 0; step < 6 && PptCore.PowerPointSlideImageRenderer.MeasureShownTableHeight(table) > room; step++) {
            foreach (PptCore.PowerPointTableCell cell in table.EnumerateAnchorCells().Select(static anchor => anchor.Cell)) {
                if (cell.Text.Length == 0) {
                    if (cell.FontSize is { } size) cell.FontSize = Smaller(size);
                    continue;
                }
                foreach (PptCore.PowerPointTextRun run in cell.Paragraphs.SelectMany(static paragraph => paragraph.Runs)) {
                    if (run.FontSize is { } size) run.FontSize = Smaller(size);
                }
            }
        }

        static OfficeLength Smaller(OfficeLength size) => OfficeLength.Points(Math.Max(1D, Math.Round(size.ToPoints() * 0.95D, 1)));
    }

    /// <summary>The height from the top of a table to the next text below it, or to the end of the slide.</summary>
    private static double GetTableRoom(PdfCore.PdfLogicalPage page, IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines, EditableBounds table, EditablePagePlacement placement, double slideHeight) {
        double room = slideHeight - table.Top;
        foreach (PdfCore.PdfLogicalTextBlock line in page.TextBlocks) {
            if (lines.Contains(line)) continue;
            EditableBounds text = MapTextLine(page, line, placement);
            if (text.Left < table.Left + table.Width && text.Left + text.Width > table.Left && text.Top > table.Top + table.Height * 0.5D) room = Math.Min(room, text.Top - table.Top);
        }
        // The edges of the text are estimates, and a table as high as on the page is right anyway.
        return Math.Max(room, table.Height) + 2D * placement.Scale;
    }
}
