namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    // Rules of one boundary drawn in pieces (per cell, per colour, as thin bars) land within a point of each other.
    private const double LatticeAxisTolerance = 1D;
    // Pieces of one rule drawn per cell meet or overlap; an authored gap of a point or more keeps them apart.
    private const double LatticeJoinGap = 0.5D;
    // A rule ending at a crossing rule's centre stops up to half the crossing stroke short of its far edge.
    private const double LatticeTouchTolerance = 1.5D;
    // Boundaries closer than this enclose no text: they are the two sides of a double rule, or the borders of
    // neighbouring cells drawn as boxes of their own.
    private const double LatticeMinimumCellSize = 3D;
    private const double LatticeBaselineTolerance = 2D;
    // An axis and two grid lines; a box has two lines in each direction.
    private const int MinimumChartRules = 3;
    private const int MaximumLatticeIntersectionChecks = 1 << 20;

    /// <summary>
    /// Recovers tables from connected networks of visible rules. Every rule in a network bounds the table's
    /// columns or rows, even when it is drawn only in the header: spreadsheet exports often separate body
    /// columns by alignment alone and draw their dividers in the header. Each text run belongs to the cell
    /// its start falls in, so a run that overflows an undivided neighbour stays with its own column.
    /// </summary>
    internal static List<PdfStructuredTable> RecoverRulingLatticeTables(PdfPageTableCandidates candidates) {
        PdfUnderstandingPageContext context = candidates.Context;
        var result = new List<PdfStructuredTable>();
        (List<PdfTableRuling> horizontal, List<PdfTableRuling> vertical) = candidates.GetLatticeRules();
        if (horizontal.Count < 2 || vertical.Count < 2) return result;
        if ((long)horizontal.Count * vertical.Count > MaximumLatticeIntersectionChecks) {
            context.SkippedTableBorders = true;
            return result;
        }

        // Union-find over rules that touch.
        int count = horizontal.Count + vertical.Count;
        var parent = new int[count];
        for (int index = 0; index < count; index++) parent[index] = index;
        context.ConsumeWork((long)horizontal.Count * vertical.Count / 64 + 1);
        for (int h = 0; h < horizontal.Count; h++) {
            PdfTableRuling across = horizontal[h];
            for (int v = 0; v < vertical.Count; v++) {
                PdfTableRuling down = vertical[v];
                if (down.Left < across.Left - LatticeTouchTolerance || down.Left > across.Right + LatticeTouchTolerance ||
                    across.Top < down.Bottom - LatticeTouchTolerance || across.Top > down.Top + LatticeTouchTolerance) continue;
                int a = Find(h), b = Find(horizontal.Count + v);
                if (a != b) parent[a] = b;
            }
        }

        JoinDoubleRules(horizontal, 0);
        JoinDoubleRules(vertical, horizontal.Count);

        var components = new Dictionary<int, (List<PdfTableRuling> Horizontal, List<PdfTableRuling> Vertical)>();
        for (int index = 0; index < count; index++) {
            context.ConsumeWork();
            int root = Find(index);
            if (!components.TryGetValue(root, out var component)) {
                component = (new List<PdfTableRuling>(), new List<PdfTableRuling>());
                components.Add(root, component);
            }
            if (index < horizontal.Count) component.Horizontal.Add(horizontal[index]);
            else component.Vertical.Add(vertical[index - horizontal.Count]);
        }

        List<PdfTextSpan>? spans = null;
        var others = new List<(List<PdfTableRuling> Horizontal, List<PdfTableRuling> Vertical)>();
        foreach (var component in components.Values) {
            context.ConsumeWork();
            PdfStructuredTable? table = Recognize(component.Horizontal, component.Vertical);
            if (table is not { HasClosedCells: true } && CloseHeadings(component.Horizontal, component.Vertical, context) is { } headed &&
                Recognize(headed, component.Vertical) is { HasClosedCells: true } complete) table = complete;
            // Boxes drawn inside a cell can touch its borders and hide the grid around them.
            if (table is not { HasClosedCells: true } && RemoveNestedBoxes(component.Horizontal, component.Vertical, context) is { } outer &&
                Recognize(outer.Horizontal, outer.Vertical) is { HasClosedCells: true } around) table = around;
            if (table is not null) result.Add(table);
            else others.Add(component);
        }
        // Closed cells that divide a single row could be a title block. Between the same borders as a table of the page
        // they are one more table of the series, such as the last rows of one that ends at the top of the page.
        PdfStructuredTable[] closed = result.Where(static table => table.HasClosedCells).ToArray();
        foreach (var component in others) {
            if (component.Horizontal.Count < 2 || component.Vertical.Count < 3) continue;
            context.ConsumeWork(component.Vertical.Count + closed.Length + 1L);
            double from = component.Vertical.Min(static rule => rule.Left), to = component.Vertical.Max(static rule => rule.Left);
            if (closed.Any(table => Math.Abs(table.Columns[0].From - from) <= LatticeMinimumCellSize &&
                    Math.Abs(table.Columns[table.Columns.Count - 1].To - to) <= LatticeMinimumCellSize) &&
                Recognize(component.Horizontal, component.Vertical, inSeries: true) is { HasClosedCells: true } next) result.Add(next);
        }
        RemoveNestedGrids(result, context);
        return PdfAdvancedUnderstandingStages.CopyAndSort(context, result, static (first, second) => {
            int order = second.YTop.CompareTo(first.YTop);
            return order != 0 ? order : first.Columns[0].From.CompareTo(second.Columns[0].From);
        }).ToList();

        PdfStructuredTable? Recognize(List<PdfTableRuling> across, List<PdfTableRuling> down, bool inSeries = false) {
            if (across.Count < 2 || down.Count < 2) return null;
            double left = double.MaxValue, right = double.MinValue, bottom = double.MaxValue, top = double.MinValue;
            var xs = new List<double>(down.Count + 2);
            var ys = new List<double>(across.Count + 2);
            foreach (PdfTableRuling line in across) {
                left = Math.Min(left, line.Left); right = Math.Max(right, line.Right);
                ys.Add(line.Top);
            }
            foreach (PdfTableRuling line in down) {
                bottom = Math.Min(bottom, line.Bottom); top = Math.Max(top, line.Top);
                xs.Add(line.Left);
            }
            foreach (PdfTableRuling line in across) { bottom = Math.Min(bottom, line.Top); top = Math.Max(top, line.Top); }
            foreach (PdfTableRuling line in down) { left = Math.Min(left, line.Left); right = Math.Max(right, line.Left); }
            xs.Add(left); xs.Add(right);
            ys.Add(bottom); ys.Add(top);
            double[] x = JoinShiftedDividers(ClusterBoundaries(xs, context), down, context);
            double[] y = ClusterBoundaries(ys, context);
            // A boundary must close at least one whole cell: a short stroke inside a cell is artwork.
            for (int pass = 0; pass < 4; pass++) {
                double[] keptX = KeepClosingBoundaries(x, y, down, vertical: true, context);
                double[] keptY = KeepClosingBoundaries(y, keptX, across, vertical: false, context);
                bool stable = keptX.Length == x.Length && keptY.Length == y.Length;
                x = keptX;
                y = keptY;
                if (stable) break;
            }
            Array.Reverse(y);
            if (x.Length < 3 || y.Length < 3 || x.Length > MaximumPositionedRecoveryColumns + 1 ||
                (long)(x.Length - 1) * (y.Length - 1) > MaximumPositionedRecoveryCells) return null;
            if (HoldsGrids(x, y)) return null;
            spans ??= candidates.GetLatticeSpans();
            return BuildLatticeTable(spans, x, y, down, across, inSeries, context);
        }

        // A grid with a smaller grid in each cell only places charts beside each other.
        bool HoldsGrids(double[] x, double[] y) {
            for (int row = 0; row + 1 < y.Length; row++) {
                for (int column = 0; column + 1 < x.Length; column++) {
                    double left = x[column] + LatticeMinimumCellSize, right = x[column + 1] - LatticeMinimumCellSize;
                    double top = y[row] - LatticeMinimumCellSize, bottom = y[row + 1] + LatticeMinimumCellSize;
                    if (CountInside(horizontal) < MinimumChartRules || CountInside(vertical) < MinimumChartRules) return false;

                    int CountInside(List<PdfTableRuling> rules) {
                        int inside = 0;
                        foreach (PdfTableRuling rule in rules) {
                            context.ConsumeWork();
                            if (rule.Left > left && rule.Right < right && rule.Bottom > bottom && rule.Top < top && ++inside == MinimumChartRules) break;
                        }
                        return inside;
                    }
                }
            }
            return true;
        }

        // Rules running side by side are one boundary between neighbours, also when they never touch: tables whose
        // cells each have a border of their own, with a little space between them.
        void JoinDoubleRules(List<PdfTableRuling> rules, int offset) {
            for (int index = 0; index < rules.Count; index++) {
                PdfTableRuling rule = rules[index];
                double position = rule.Horizontal ? rule.Top : rule.Left;
                double from = rule.Horizontal ? rule.Left : rule.Bottom, to = rule.Horizontal ? rule.Right : rule.Top;
                for (int other = index + 1; other < rules.Count; other++) {
                    context.ConsumeWork();
                    PdfTableRuling next = rules[other];
                    if ((rule.Horizontal ? next.Top : next.Left) - position >= LatticeMinimumCellSize) break;
                    double nextFrom = rule.Horizontal ? next.Left : next.Bottom, nextTo = rule.Horizontal ? next.Right : next.Top;
                    // A line of the page's own beside the table shares neither end with it.
                    if (Math.Min(to, nextTo) - Math.Max(from, nextFrom) < Math.Min(to - from, nextTo - nextFrom) / 2D ||
                        Math.Min(Math.Abs(from - nextFrom), Math.Abs(to - nextTo)) > LatticeMinimumCellSize) continue;
                    int a = Find(offset + index), b = Find(offset + other);
                    if (a != b) parent[a] = b;
                }
            }
        }

        int Find(int node) {
            while (parent[node] != node) {
                parent[node] = parent[parent[node]];
                node = parent[node];
            }
            return node;
        }
    }

    internal static List<PdfTextSpan> CollectLatticeSpans(IReadOnlyList<TextLayoutEngine.TextLine> lines, PdfUnderstandingPageContext context) {
        var spans = new List<PdfTextSpan>();
        var seen = new HashSet<PdfTextSpan>();
        foreach (TextLayoutEngine.TextLine line in lines) {
            foreach (PdfTextSpan span in line.Spans) {
                context.ConsumeWork();
                // Producers clip each cell's text to its cell, so a tight clip still leaves the text readable;
                // only invisible runs stay out.
                if (span.IsArtifactContent || string.IsNullOrWhiteSpace(span.Text) || !span.IsVisible || span.Color?.A <= 3 ||
                    !IsFiniteRulingCoordinate(span.X) || !IsFiniteRulingCoordinate(span.Y)) continue;
                if (seen.Add(span)) spans.Add(span);
            }
        }
        return spans;
    }

    /// <summary>Joins the pieces of each straight rule, bridging the small gaps producers leave at joints.</summary>
    internal static List<PdfTableRuling> MergeLatticeRules(IReadOnlyList<PdfTableRuling> rulings, bool horizontal,
        PdfUnderstandingPageContext context) {
        PdfTableRuling[] sorted = System.Buffers.ArrayPool<PdfTableRuling>.Shared.Rent(Math.Max(1, rulings.Count));
        int count = 0;
        foreach (PdfTableRuling line in rulings) {
            context.ConsumeWork();
            if (line.Horizontal == horizontal) sorted[count++] = line;
        }
        // Charges the copy a separate sorted array would make.
        if (count > 0) context.ConsumeWork(count);
        PdfAdvancedUnderstandingStages.SortInPlace(context, sorted, 0, count, horizontal ? s_rulingTopOrder : s_rulingLeftOrder);
        var result = new PdfTableRulingBuffer(count);
        var group = new List<(double From, double To)>();
        try {
            for (int start = 0; start < count;) {
                double first = horizontal ? sorted[start].Top : sorted[start].Left;
                double sum = 0D;
                int end = start;
                group.Clear();
                while (end < count && (horizontal ? sorted[end].Top : sorted[end].Left) - first <= LatticeAxisTolerance) {
                    context.ConsumeWork();
                    PdfTableRuling line = sorted[end];
                    sum += horizontal ? line.Top : line.Left;
                    group.Add(horizontal ? (line.Left, line.Right) : (line.Bottom, line.Top));
                    end++;
                }
                double coordinate = sum / (end - start);
                group.Sort(static (a, b) => a.From.CompareTo(b.From));
                double from = group[0].From, to = group[0].To;
                for (int index = 1; index < group.Count; index++) {
                    context.ConsumeWork();
                    if (group[index].From <= to + LatticeJoinGap) {
                        to = Math.Max(to, group[index].To);
                        continue;
                    }
                    result.Add(CreateSegment(horizontal, coordinate, from, to));
                    from = group[index].From;
                    to = group[index].To;
                }
                result.Add(CreateSegment(horizontal, coordinate, from, to));
                start = end;
            }
        } finally {
            System.Buffers.ArrayPool<PdfTableRuling>.Shared.Return(sorted);
        }
        return result.ToList();
    }

    private static readonly Comparison<PdfTableRuling> s_rulingTopOrder = static (a, b) => a.Top.CompareTo(b.Top);
    private static readonly Comparison<PdfTableRuling> s_rulingLeftOrder = static (a, b) => a.Left.CompareTo(b.Left);

    /// <summary>
    /// Keeps the outer boundaries and every inner one some rule of that orientation draws across a whole cell
    /// of the crossing boundaries (both arrays ascending).
    /// </summary>
    private static double[] KeepClosingBoundaries(double[] boundaries, double[] crossing, List<PdfTableRuling> rules, bool vertical,
        PdfUnderstandingPageContext context) {
        if (boundaries.Length < 3) return boundaries;
        var kept = new List<double>(boundaries.Length) { boundaries[0] };
        for (int index = 1; index < boundaries.Length - 1; index++) {
            double boundary = boundaries[index];
            bool closes = false;
            foreach (PdfTableRuling rule in rules) {
                context.ConsumeWork();
                if (Math.Abs((vertical ? rule.Left : rule.Top) - boundary) > LatticeMinimumCellSize) continue;
                double from = vertical ? rule.Bottom : rule.Left, to = vertical ? rule.Top : rule.Right;
                for (int cell = 0; cell + 1 < crossing.Length; cell++) {
                    if (crossing[cell] > from - LatticeMinimumCellSize && crossing[cell + 1] < to + LatticeMinimumCellSize) { closes = true; break; }
                }
                if (closes) break;
            }
            if (closes) kept.Add(boundary);
        }
        kept.Add(boundaries[boundaries.Length - 1]);
        return kept.Count == boundaries.Length ? boundaries : kept.ToArray();
    }

    /// <summary>
    /// Splits a run that crosses drawn dividers into its cells, between words only. Boundaries not drawn through
    /// the run's row (<paramref name="drawn"/>) are overflow: the text stays in the cell to their left.
    /// </summary>
    private static bool TrySplitAtColumns(PdfTextSpan span, double[] x, bool[] drawn, int firstColumn, int row, int columnCount,
        List<PdfTextSpan>?[] cells, Dictionary<PdfTextSpan, PdfTextSpan> fragments) {
        string text = span.Text;
        if (Math.Abs(span.RotationDegrees) > 0.01D || !TryGetCharacterBoundaries(span, out double[] boundaries) ||
            boundaries.Length != text.Length + 1) return false;
        int start = 0;
        while (start < text.Length) {
            int column = ColumnOf(start);
            int end = start + 1;
            while (end < text.Length && ColumnOf(end) == column) end++;
            // A divider through the middle of a word does not separate values; only split between words.
            if (end < text.Length && !char.IsWhiteSpace(text[end - 1]) && !char.IsWhiteSpace(text[end])) return false;
            int first = start, last = end - 1;
            while (first <= last && char.IsWhiteSpace(text[first])) first++;
            while (last >= first && char.IsWhiteSpace(text[last])) last--;
            if (first <= last) {
                PdfTextSpan piece = span.WithVisualText(text.Substring(first, last - first + 1)).WithOffset(boundaries[first], 0D);
                piece.VisualGlyphLengths = span.SliceVisualGlyphLengths(first, last - first + 1);
                // Line building measures gaps from each piece's own width, not the whole run's.
                piece.SetLogicalLayoutAdvance(boundaries[last + 1] - boundaries[first]);
                fragments[piece] = span;
                (cells[row * columnCount + column] ??= new List<PdfTextSpan>()).Add(piece);
            }
            start = end;
        }
        return true;

        int ColumnOf(int index) {
            double centre = span.X + (boundaries[index] + boundaries[index + 1]) / 2D;
            int column = firstColumn;
            for (int next = firstColumn + 1; next < columnCount && centre >= x[next]; next++) {
                if (drawn[next]) column = next;
            }
            return column;
        }
    }

    // A run that lost white space at its front keeps where its characters stand apart from their advances.
    private static bool TryGetCharacterBoundaries(PdfTextSpan span, out double[] boundaries) {
        if (span.LeadingTrimmedCharacterBoundaries is not { } trimmed) return PdfTextAdvanceProjection.TryGetResolvedBoundaries(span, out boundaries);
        boundaries = trimmed;
        return true;
    }

    private static bool IsQuarterTurned(PdfTextSpan span) =>
        span.RotationDegrees != 0D && Math.Abs(Math.Cos(span.RotationDegrees * Math.PI / 180D)) <= 0.02D;

    private static double ClipEnd(PdfTextSpan span, double end) =>
        span.ClipPath is PdfPageClipPath clip && clip.IsRectangle ? Math.Min(end, clip.X + clip.Width) : end;

    /// <summary>
    /// The span of a run's painted characters. Character boundaries give it exactly; without them a run far wider
    /// than its characters could be (word spacing stretching a space the decoder trimmed) keeps its ink at the end.
    /// Boundaries are only looked up for runs whose advance reaches past a column boundary.
    /// </summary>
    private static (double Start, double End, bool Reliable) VisibleExtent(PdfTextSpan span, double[] x) {
        double start = span.X, end = span.X + Math.Max(0D, span.Advance);
        bool spansBoundary = false;
        for (int index = 1; index < x.Length - 1 && !spansBoundary; index++) {
            spansBoundary = x[index] > start + 0.5D && x[index] < end - LatticeAxisTolerance;
        }
        string text = span.Text;
        bool padded = text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[text.Length - 1]));
        if (!spansBoundary && !padded) return (start, end, true);
        if (Math.Abs(span.RotationDegrees) <= 0.01D && TryGetCharacterBoundaries(span, out double[] boundaries) &&
            boundaries.Length == text.Length + 1) {
            int first = 0, last = text.Length - 1;
            while (first <= last && char.IsWhiteSpace(text[first])) first++;
            while (last >= first && char.IsWhiteSpace(text[last])) last--;
            if (first <= last) return (span.X + boundaries[first], span.X + boundaries[last + 1], true);
        }
        double size = Math.Max(1D, span.FontSize);
        double plausible = text.Trim().Length * size + 2D * size;
        if (end - start > plausible) return (end - plausible + 2D * size, end, false);
        return (start, end, true);
    }

    /// <summary>
    /// Where no rule separates two rows within a column, the cell spans both: its text, which a producer
    /// often centres vertically, belongs to the span's top cell.
    /// </summary>
    private static void MergeVerticalSpans(List<PdfTextSpan>?[] cells, double[] x, double[] y, List<PdfTableRuling> horizontals,
        PdfUnderstandingPageContext context) {
        int columnCount = x.Length - 1, rowCount = y.Length - 1;
        for (int column = 0; column < columnCount; column++) {
            int top = 0;
            for (int row = 1; row < rowCount; row++) {
                context.ConsumeWork();
                int position = row * columnCount + column;
                List<PdfTextSpan>? runs = cells[position];
                if (Drawn(y[row], x[column], x[column + 1])) { top = row; continue; }
                int anchor = top * columnCount + column;
                List<PdfTextSpan>? target = cells[anchor];
                // Text in a cell whose top neighbour already has text joins it only as the next line of the
                // same paragraph; text further down is a cell of its own behind a border that does not show
                // (painted in the fill's colour).
                if (runs is not null && target is not null && !ContinuesParagraph(target, runs)) { top = row; continue; }
                if (target is null) cells[anchor] = runs;
                else if (runs is not null) target.AddRange(runs);
                cells[position] = null;
            }
        }
        // The next line of a paragraph sits a line below in the same font, size and colour.
        static bool ContinuesParagraph(List<PdfTextSpan> above, List<PdfTextSpan> below) {
            // The lines of a turned label lie side by side.
            if (above.TrueForAll(IsQuarterTurned) && below.TrueForAll(IsQuarterTurned)) return true;
            PdfTextSpan last = above[0], next = below[0];
            foreach (PdfTextSpan span in above) if (span.Y < last.Y) last = span;
            foreach (PdfTextSpan span in below) if (span.Y > next.Y) next = span;
            double gap = last.Y - next.Y, size = Math.Max(last.FontSize, next.FontSize);
            return size > 0D && gap > 0D && gap <= size * MaximumParagraphLeading && Math.Abs(last.FontSize - next.FontSize) <= 0.5D &&
                string.Equals(last.BaseFont, next.BaseFont, StringComparison.Ordinal) && Nullable.Equals(last.Color, next.Color);
        }

        // A merged cell has no rule across it at all; rules inset from the frame or broken at a joint still
        // cover most of the column.
        bool Drawn(double boundary, double left, double right) {
            double covered = 0D;
            foreach (PdfTableRuling rule in horizontals) {
                context.ConsumeWork();
                if (Math.Abs(rule.Top - boundary) > LatticeMinimumCellSize) continue;
                covered += Math.Max(0D, Math.Min(rule.Right, right) - Math.Max(rule.Left, left));
            }
            return covered >= (right - left) / 2D;
        }
    }


    /// <summary>
    /// A body row holding several data rows the producer did not rule apart: most cells share three lines or
    /// more, or three cells or more all hold a line on each of two shared baselines (values rarely wrap in
    /// every column at once). The key column takes part: a single label beside lists is one row of lists. So do
    /// most of the row's lines: paragraphs that start side by side and run on alone are the cells of one row.
    /// </summary>
    private static bool IsFoldedRow(List<(double Y, int Column)> baselines, int lines, int filledColumns) {
        if (filledColumns >= 3 && CountBaselinesInEveryColumn(baselines, filledColumns) is int complete && complete >= 2 && complete * 2 > lines) return true;
        int shared = CountSharedBaselines(baselines, filledColumns, out int withKey);
        return shared >= 3 && withKey * 4 >= shared * 3 && shared * 3 > lines * 2;
    }

    /// <summary>
    /// Whether each line of a cell ends because the next line's first word would not fit beside it: text wrapped
    /// inside its cell, not separate values stacked in it. A paragraph runs on over three lines or more somewhere in the cell.
    /// </summary>
    private static bool WrapsInCell(List<TextLayoutEngine.TextLine> lines, double left, double right, out bool paragraph) {
        bool phrase = !lines.TrueForAll(IsSingleWord), wraps = true;
        int wrapped = 0;
        paragraph = false;
        for (int index = 0; index + 1 < lines.Count; index++) {
            bool single = IsSingleWord(lines[index]);
            // One word per line is stacked data, but a long word can take a line of a phrase.
            wrapped = phrase && WrapsInto(lines[index], lines[index + 1], left, right) ? wrapped + 1 : 0;
            wraps &= wrapped > 0 && !single;
            paragraph |= wrapped >= 2;
        }
        return wraps;

        static bool IsSingleWord(TextLayoutEngine.TextLine line) => !line.Text.Trim().Any(static character => character == ' ');
    }

    /// <summary>Whether the next line's first word had no room left at the end of a line.</summary>
    private static bool WrapsInto(TextLayoutEngine.TextLine line, TextLayoutEngine.TextLine next, double left, double right) {
        string text = line.Text.Trim(), following = next.Text.Trim();
        double lineWidth = line.XEnd - line.XStart, nextWidth = next.XEnd - next.XStart;
        if (text.Length == 0 || following.Length == 0 || lineWidth <= 0D || nextWidth <= 0D) return false;
        int wordLength = following.IndexOf(' ');
        if (wordLength < 0) wordLength = following.Length;
        double space = lineWidth / text.Length, word = nextWidth * wordLength / following.Length;
        // The cell's padding is taken as the inset of its text from the left border, on both sides, but no
        // more than two characters: centred or right-aligned text sits further in without wrapping sooner.
        double padding = Math.Min(Math.Max(0D, line.XStart - left), space * 2D);
        return line.XEnd + space + word > right - padding;
    }

    /// <summary>Whether a cell names its value on a line in another font, as the boxes of a form do.</summary>
    private static bool StartsWithLabel(List<TextLayoutEngine.TextLine> lines) =>
        !string.Equals(lines[0].Spans[0].BaseFont, lines[1].Spans[0].BaseFont, StringComparison.Ordinal);

    /// <summary>
    /// Whether cells of a row hold nothing but figures, one below another on the same lines, and the row's label has a
    /// line for most of them: rows of data without rules between them, however wide their figures fill the cells.
    /// </summary>
    private static bool StacksFigures(List<(double Y, int Column)> baselines, List<(double Y, int Column)> figures, List<PdfTextSpan> runs, PdfUnderstandingPageContext context) {
        if (figures.Count < 5) return false;
        int key = baselines.Min(static line => line.Column), first = figures[0].Column, shared = 0, labelled = 0;
        if (figures.Exists(line => line.Column == key)) return false;
        context.ConsumeWork(baselines.Count + figures.Count);
        var labels = new List<double>();
        foreach ((double y, int column) in baselines) if (column == key) labels.Add(y);
        var others = new List<double>();
        var own = new List<double>();
        foreach ((double y, int column) in figures) (column == first ? own : others).Add(y);
        labels.Sort();
        others.Sort();
        own.Sort();
        bool single = others.Count == 0;
        double fontSize = runs.Max(static run => run.FontSize);
        foreach ((double y, int column) in figures) {
            context.ConsumeWork();
            if (column != first || !single && !HasLineAt(others, y)) continue;
            shared++;
            if (HasLineAt(labels, y) || !single && FindLinesAround(labels, own, y, fontSize) is not null) labelled++;
        }
        // One column of figures says less than several, so each of its lines needs its label and each label its figure.
        if (single) return shared >= 5 && labelled == shared && labels.Count == shared;
        return shared >= 3 && shared * 3 >= CountLongestCell(figures) * 2 && labelled * 4 >= shared * 3;
    }

    private static bool HasLineAt(List<double> sorted, double y) {
        int index = sorted.BinarySearch(y - LatticeBaselineTolerance);
        if (index < 0) index = ~index;
        return index < sorted.Count && sorted[index] <= y + LatticeBaselineTolerance;
    }

    /// <summary>
    /// The two lines of a wrapped label whose figures are set half way between them, or null. Its row is two lines high, so the
    /// figures of the next one are further away than these lines are. Closer ones are the parts of a wrapped figure.
    /// </summary>
    private static (double Above, double Below)? FindLinesAround(List<double> sorted, List<double> figures, double y, double fontSize) {
        int index = sorted.BinarySearch(y);
        if (index < 0) index = ~index;
        if (index == 0 || index >= sorted.Count) return null;
        double below = sorted[index - 1], above = sorted[index];
        if (above - below > fontSize * MaximumParagraphLeading || Math.Abs(above + below - 2D * y) > LatticeBaselineTolerance) return null;
        double reach = (above - below) * 1.2D;
        int next = figures.BinarySearch(y - reach);
        if (next < 0) next = ~next;
        for (; next < figures.Count && figures[next] < y + reach; next++) {
            if (Math.Abs(figures[next] - y) > LatticeBaselineTolerance) return null;
        }
        return (above, below);
    }

    /// <summary>Whether a cell's lines are figures, or the dashes that stand for a missing one.</summary>
    private static bool HoldsFigures(List<TextLayoutEngine.TextLine> lines) {
        int figures = 0;
        foreach (TextLayoutEngine.TextLine line in lines) {
            PdfUnicodeScalarAnalysis.CountCharacters(line.Text, out int letters, out int digits, out _);
            if (letters > 0) return false;
            if (digits > 0) figures++;
            else if (line.Text.Trim() is not ("-" or "\u2013" or "\u2014" or "\u2212")) return false;
        }
        return lines.Count >= 3 && figures * 2 >= lines.Count;
    }

    /// <summary>Whether most lines of a cell set two numbers apart: columns that no rule parts.</summary>
    private static bool SetsNumbersSideBySide(List<TextLayoutEngine.TextLine> lines) {
        int apart = 0;
        foreach (TextLayoutEngine.TextLine line in lines) {
            string[] words = line.Text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
            // "12 345" is one number with its thousands set apart, and "12 (3%)" a number with its share.
            if (words.Length >= 2 && char.IsDigit(words[0][words[0].Length - 1]) && char.IsDigit(words[1][0]) &&
                (words[1].Length != 3 || words[0].Length > 3)) apart++;
        }
        return apart * 2 > lines.Count;
    }

    // The boundaries between the lines of a row, half way between the text of one and the next. The two lines of a label
    // with its figures between them are one row.
    private static void AddLineBoundaries(List<double> boundaries, List<(double Y, int Column)> baselines, List<(double Y, int Column)> figures, double fontSize,
        PdfUnderstandingPageContext context) {
        double[] ys = baselines.Select(static line => line.Y).OrderByDescending(static y => y).ToArray();
        int key = baselines.Min(static line => line.Column);
        List<double> labels = baselines.Where(line => line.Column == key).Select(static line => line.Y).OrderBy(static y => y).ToList();
        List<double> values = figures.Select(static line => line.Y).OrderBy(static y => y).ToList();
        var wrapped = new List<(double Above, double Below)>();
        foreach ((double y, _) in figures) {
            context.ConsumeWork(wrapped.Count + 1L);
            if (!HasLineAt(labels, y) && FindLinesAround(labels, values, y, fontSize) is { } label && !wrapped.Contains(label)) wrapped.Add(label);
        }
        for (int index = 1; index < ys.Length; index++) {
            context.ConsumeWork(wrapped.Count + 1L);
            double above = ys[index - 1], below = ys[index];
            if (above - below > LatticeBaselineTolerance && !wrapped.Exists(label => above <= label.Above && below >= label.Below)) boundaries.Add((above + below) / 2D + fontSize * 0.3D);
        }
    }

    private static int CountLongestCell(List<(double Y, int Column)> baselines) {
        int longest = 0;
        // Lines are listed cell by cell.
        for (int index = 0, count = 0; index < baselines.Count; index++) {
            count = index > 0 && baselines[index].Column == baselines[index - 1].Column ? count + 1 : 1;
            longest = Math.Max(longest, count);
        }
        return longest;
    }

    private static int CountBaselinesInEveryColumn(List<(double Y, int Column)> baselines, int filledColumns) {
        if (baselines.Count < filledColumns * 2) return 0;
        baselines.Sort(static (a, b) => b.Y.CompareTo(a.Y));
        var columns = new HashSet<int>();
        int shared = 0;
        for (int start = 0; start < baselines.Count;) {
            int end = start;
            columns.Clear();
            while (end < baselines.Count && baselines[start].Y - baselines[end].Y <= LatticeBaselineTolerance) {
                columns.Add(baselines[end].Column);
                end++;
            }
            if (columns.Count >= filledColumns) shared++;
            start = end;
        }
        return shared;
    }

    private static int CountSharedBaselines(List<(double Y, int Column)> baselines, int filledColumns, out int withKey) {
        withKey = 0;
        // Fewer lines than three per filled cell is wrapped text in some cells (top-aligned cells share their
        // first lines), not data folded across the row.
        if (filledColumns < 2 || baselines.Count < filledColumns * 3) return 0;
        baselines.Sort(static (a, b) => b.Y.CompareTo(a.Y));
        int required = Math.Max(2, (int)Math.Ceiling(filledColumns * 0.6D));
        int key = baselines.Min(static line => line.Column);
        var columns = new HashSet<int>();
        int shared = 0;
        for (int start = 0; start < baselines.Count;) {
            int end = start;
            columns.Clear();
            while (end < baselines.Count && baselines[start].Y - baselines[end].Y <= LatticeBaselineTolerance) {
                columns.Add(baselines[end].Column);
                end++;
            }
            if (columns.Count >= required) {
                shared++;
                if (columns.Contains(key)) withKey++;
            }
            start = end;
        }
        return shared;
    }

    private static double[] ClusterBoundaries(List<double> values, PdfUnderstandingPageContext context) {
        double[] ordered = PdfAdvancedUnderstandingStages.CopyAndSort(context, values, static (a, b) => a.CompareTo(b));
        var result = new List<double>();
        foreach (double value in ordered) {
            context.ConsumeWork();
            if (result.Count > 0 && value - result[result.Count - 1] < LatticeMinimumCellSize) continue;
            result.Add(value);
        }
        // The outer edge wins over a boundary just inside it, so the frame keeps its full extent.
        if (result.Count > 1 && ordered.Length > 0 && ordered[ordered.Length - 1] - result[result.Count - 1] > 0D) {
            result[result.Count - 1] = ordered[ordered.Length - 1];
        }
        return result.ToArray();
    }

    /// <summary>
    /// A line of text that runs over a divider other rows have and this one does not stays in the cell it starts in,
    /// also when the producer wrote it in several runs. Runs that both keep to their columns are values of their own,
    /// unless they touch or another line of the row runs over the boundary between them.
    /// </summary>
    private static void JoinTextAcrossUndrawnDividers(List<PdfTextSpan>?[] cells, double[] x, int rowCount,
        List<PdfTableRuling> verticals, Dictionary<PdfTextSpan, PdfTextSpan> fragments, PdfUnderstandingPageContext context) {
        int columnCount = x.Length - 1;
        var rowRuns = new List<(PdfTextSpan Run, int Column, int Line)>();
        var moves = new List<(PdfTextSpan Run, int Target)>();
        for (int row = 0; row < rowCount; row++) {
            rowRuns.Clear();
            moves.Clear();
            for (int column = 0; column < columnCount; column++) {
                foreach (PdfTextSpan run in cells[row * columnCount + column] ?? Enumerable.Empty<PdfTextSpan>()) {
                    // A turned run does not extend along the row.
                    if (Math.Abs(run.RotationDegrees) <= 1D) rowRuns.Add((run, column, 0));
                }
            }
            if (rowRuns.Count < 2) continue;
            context.ConsumeWork(rowRuns.Count);
            // Runs of one line can differ a little in height, so lines are found before their runs are ordered.
            rowRuns.Sort(static (left, right) => right.Run.Y.CompareTo(left.Run.Y));
            double lineY = rowRuns[0].Run.Y;
            for (int index = 1, line = 0; index < rowRuns.Count; index++) {
                (PdfTextSpan run, int column, _) = rowRuns[index];
                if (lineY - run.Y > 0.5D) {
                    line++;
                    lineY = run.Y;
                }
                rowRuns[index] = (run, column, line);
            }
            rowRuns.Sort(static (left, right) => left.Line != right.Line ? left.Line.CompareTo(right.Line) : left.Run.X.CompareTo(right.Run.X));
            for (int index = 1; index < rowRuns.Count; index++) {
                (PdfTextSpan previous, int target, int previousLine) = rowRuns[index - 1];
                (PdfTextSpan run, int column, int line) = rowRuns[index];
                if (column <= target || line != previousLine) continue;
                double previousEnd = ClipEnd(previous, GetExtent(previous).End);
                double gap = GetExtent(run).Start - previousEnd;
                if (gap > run.FontSize * 0.5D ||
                    previousEnd <= x[column] + LatticeAxisTolerance && gap > run.FontSize * 0.1D) continue;
                double middle = run.Y + Math.Max(0D, run.FontSize) * 0.3D;
                context.ConsumeWork(verticals.Count);
                if (verticals.Any(divider => divider.Left > x[target] + LatticeMinimumCellSize && divider.Left <= x[column] + LatticeMinimumCellSize &&
                    middle >= divider.Bottom - LatticeTouchTolerance && middle <= divider.Top + LatticeTouchTolerance)) continue;
                moves.Add((run, target));
                rowRuns[index] = (run, target, line);
            }
            if (moves.Count == 0) continue;
            // The run a moved one follows stays in the target cell, so that cell is never empty.
            context.ConsumeWork(rowRuns.Count);
            var moved = new HashSet<PdfTextSpan>(moves.Select(static move => move.Run));
            for (int cell = row * columnCount; cell < (row + 1) * columnCount; cell++) {
                if (cells[cell] is List<PdfTextSpan> source && source.RemoveAll(moved.Contains) > 0 && source.Count == 0) cells[cell] = null;
            }
            foreach ((PdfTextSpan run, int target) in moves) cells[row * columnCount + target]!.Add(run);
        }

        // A piece of a split run keeps the advance of the whole run. Its own width is the one it is laid out with.
        (double Start, double End) GetExtent(PdfTextSpan run) {
            if (fragments.ContainsKey(run)) return (run.X, run.X + run.LogicalLayoutAdvance);
            (double start, double end, _) = VisibleExtent(run, x);
            return (start, end);
        }
    }

    private static PdfStructuredTable? BuildLatticeTable(List<PdfTextSpan> spans, double[] x, double[] y,
        List<PdfTableRuling> verticals, List<PdfTableRuling> horizontals, bool inSeries, PdfUnderstandingPageContext context,
        bool linesAreRows = false, bool rowsAreKnown = false) {
        int columnCount = x.Length - 1, rowCount = y.Length - 1;
        var cells = new List<PdfTextSpan>?[rowCount * columnCount];
        // Pieces of runs split at a divider map back to their run, which the table owns as a whole.
        var fragments = new Dictionary<PdfTextSpan, PdfTextSpan>();
        bool[] drawn = new bool[columnCount + 1];
        int owned = 0;
        foreach (PdfTextSpan span in spans) {
            context.ConsumeWork();
            // The run's first visible character places it in a column; the middle of its text height places it
            // in a row. Word spacing can stretch a leading space across a whole column.
            double middle = span.Y + Math.Max(0D, span.FontSize) * 0.3D;
            if (IsQuarterTurned(span)) {
                // A label running up or down its cell is placed by its middle and never crosses a column divider.
                double turn = Math.Sign(Math.Sin(span.RotationDegrees * Math.PI / 180D));
                double across = span.X - turn * Math.Max(0D, span.FontSize) * 0.3D, along = span.Y + turn * Math.Max(0D, span.Advance) / 2D;
                // A label longer than the grid is high starts in its cell and runs out of it.
                if (along > y[0] || along < y[rowCount]) along = span.Y;
                if (along > y[0] || along < y[rowCount] || across < x[0] || across > x[columnCount]) continue;
                owned++;
                (cells[Locate(y, along, ascending: false) * columnCount + Locate(x, across, ascending: true)] ??= new List<PdfTextSpan>()).Add(span);
                continue;
            }
            if (middle > y[0] || middle < y[rowCount]) continue;
            (double inkStart, double inkEnd, bool reliable) = VisibleExtent(span, x);
            double start = inkStart + 0.5D;
            if (start < x[0] || start > x[columnCount]) continue;
            int column = Locate(x, start, ascending: true);
            int row = Locate(y, middle, ascending: false);
            // Text overflowing into an undivided neighbour, as spreadsheets let it, stays in its own cell. A run
            // that crosses a drawn divider (a whole row written as one string) is split at the divider by its
            // character positions; without them its cells are in doubt and the grid declines.
            double end = ClipEnd(span, inkEnd);
            bool crosses = false;
            if (reliable && column + 1 < columnCount && x[column + 1] < end - LatticeAxisTolerance)
                Array.Clear(drawn, 0, drawn.Length);
            for (int boundary = column + 1; reliable && boundary < columnCount && x[boundary] < end - LatticeAxisTolerance; boundary++) {
                foreach (PdfTableRuling divider in verticals) {
                    context.ConsumeWork();
                    if (Math.Abs(divider.Left - x[boundary]) <= LatticeMinimumCellSize &&
                        middle >= divider.Bottom - LatticeTouchTolerance && middle <= divider.Top + LatticeTouchTolerance) {
                        drawn[boundary] = crosses = true;
                        break;
                    }
                }
            }
            owned++;
            if (!crosses) {
                (cells[row * columnCount + column] ??= new List<PdfTextSpan>()).Add(span);
                continue;
            }
            if (!TrySplitAtColumns(span, x, drawn, column, row, columnCount, cells, fragments)) return null;
        }
        if (owned == 0) return null;
        // Rules that close every filled cell and divide columns are a table whatever its cells hold, and say which
        // cells are merged. A grid with open cells has only its text to go by.
        int[]? regions = FindEnclosedCells(x, y, verticals, horizontals, cells, inSeries, context, out bool separateBoxes, out bool[] closed);
        if (separateBoxes) return null;
        bool enclosed = regions is not null;
        if (regions is not null) JoinMergedCells(regions, closed, cells, x, fragments, context);
        else {
            JoinTextAcrossUndrawnDividers(cells, x, rowCount, verticals, fragments, context);
            MergeVerticalSpans(cells, x, y, horizontals, context);
        }

        var values = new string[rowCount][];
        var baselines = new List<(double Y, int Column)>();
        var figures = new List<(double Y, int Column)>();
        var lineBoundaries = new List<double>();
        var rowRuns = new List<PdfTextSpan>[rowCount];
        bool[] usedColumns = new bool[columnCount];
        var wrappedCells = new List<(int Row, List<CellLine> Lines)>?[columnCount];
        int fullRows = 0, foldedRows = 0, textRows = 0, filledCells = 0;
        long textLength = 0;
        for (int row = 0; row < rowCount; row++) {
            values[row] = new string[columnCount];
            rowRuns[row] = new List<PdfTextSpan>();
            int filled = 0, multiLine = 0, stacked = 0;
            bool paragraph = false, labelWraps = false, sideBySide = false;
            baselines.Clear();
            figures.Clear();
            for (int column = 0; column < columnCount; column++) {
                context.ConsumeWork();
                List<PdfTextSpan>? runs = cells[row * columnCount + column];
                if (runs is null) { values[row][column] = string.Empty; continue; }
                if (runs.Count == 1) {
                    // Most cells hold one run; it is its own line, read in logical order as line layout reads it.
                    values[row][column] = PdfTextDirectionAnalysis.GetLogicalText(runs[0]).Trim();
                    baselines.Add((runs[0].Y, column));
                } else {
                    List<TextLayoutEngine.TextLine> cellLines = TextLayoutEngine.BuildLines(runs, context.LayoutOptions.ToEngineOptions(),
                        context.ConsumeWorkCallback, context.CancellationCheck);
                    cellLines = TextLayoutEngine.OrderByDominantQuarterTurn(cellLines);
                    values[row][column] = string.Join(" ", cellLines.Select(static line => line.Text.Trim()).Where(static text => text.Length > 0));
                    foreach (TextLayoutEngine.TextLine line in cellLines) baselines.Add((line.Y, column));
                    if (cellLines.Count > 1) {
                        multiLine++;
                        AddWrappedCell(wrappedCells, row, column, cellLines);
                        bool wraps = WrapsInCell(cellLines, x[column], x[column + 1], out bool runsOn);
                        if (!wraps && !StartsWithLabel(cellLines)) stacked++;
                        paragraph |= runsOn;
                        if (HoldsFigures(cellLines)) {
                            foreach (TextLayoutEngine.TextLine line in cellLines) figures.Add((line.Y, column));
                            sideBySide |= SetsNumbersSideBySide(cellLines);
                        }
                        else if (figures.Count == 0 && wraps) labelWraps = true;
                    }
                }
                int length = values[row][column].Length;
                if (length > 0) filledCells++;
                textLength += length;
                foreach (PdfTextSpan run in runs) {
                    PdfTextSpan source = fragments.TryGetValue(run, out PdfTextSpan? whole) ? whole : run;
                    if (!ReferenceEquals(source, run) && rowRuns[row].Contains(source)) continue;
                    rowRuns[row].Add(source);
                }
                usedColumns[column] = true;
                filled++;
            }
            if (filled >= 2) fullRows++;
            // The first row with text is the header, whose cells may all wrap to the same lines; a body row where
            // most multi-line cells wrap is one row of long values, not several rows folded together. So is a row of
            // closed cells with a paragraph in one of them.
            if (!rowsAreKnown && textRows > 0 && !labelWraps && StacksFigures(baselines, figures, rowRuns[row], context)) {
                // The text says better where columns without rules are.
                if (sideBySide || linesAreRows) return null;
                AddLineBoundaries(lineBoundaries, baselines, figures, rowRuns[row].Max(static run => run.FontSize), context);
            }
            else if (!rowsAreKnown && textRows > 0 && !(enclosed && paragraph) && stacked * 2 >= multiLine && IsFoldedRow(baselines, CountLongestCell(baselines), filled)) foldedRows++;
            if (filled > 0) textRows++;
        }
        if (lineBoundaries.Count > 0) {
            // The lines are the rows, so the grid is read again as if each had its rule.
            if ((long)(rowCount + lineBoundaries.Count) * columnCount > MaximumPositionedRecoveryCells) return null;
            var ruled = new List<PdfTableRuling>(horizontals);
            foreach (double boundary in lineBoundaries) ruled.Add(CreateSegment(horizontal: true, boundary, x[0], x[columnCount]));
            return BuildLatticeTable(spans, x, y.Concat(lineBoundaries).OrderByDescending(static value => value).ToArray(), verticals, ruled,
                inSeries, context, linesAreRows: true);
        }
        // Rows whose cells hold several lines on shared baselines are rows the producer did not rule (rules only
        // above and below a block of data). When they make up a good part of the table the grid would fold them
        // together; a wrapped header among ruled rows is not that.
        if (foldedRows * 3 >= textRows) return null;

        JoinBrokenWords(values, wrappedCells, x);

        // Columns with no text anywhere come from doubled borders, decorative edges and stray dividers, unless their
        // cells are drawn as wide as any other: columns left to fill in, or without a value on this page.
        double blankWidth = MinimumBlankWidth(x, usedColumns);
        var keptColumns = new List<int>(columnCount);
        int filledColumns = 0;
        for (int column = 0, next; column < columnCount; column = next) {
            next = column + 1;
            if (usedColumns[column]) {
                filledColumns++;
                keptColumns.Add(column);
                continue;
            }
            while (next < columnCount && !usedColumns[next]) next++;
            if (regions is null || x[next] - x[column] < blankWidth) continue;
            for (int blank = column; blank < next; blank++) {
                if (IsDrawnColumn(regions, blank, columnCount, context)) keptColumns.Add(blank);
            }
        }
        if (filledColumns < 2) return null;
        // Without closed cells, most rows of a table fill two cells or more and its values are short.
        bool ruledTable = fullRows > 0 && enclosed;
        if (!ruledTable && (fullRows < 2 || fullRows * 2 < textRows ||
            filledCells < (long)textRows * keptColumns.Count * 0.35D || textLength > filledCells * 80L)) return null;

        var table = new PdfStructuredTable { Kind = "ruling-lattice", HasClosedCells = ruledTable, YTop = y[0], YBottom = y[rowCount] };
        for (int index = 0; index < keptColumns.Count; index++) {
            int column = keptColumns[index];
            // A dropped empty column's width goes to its left neighbour so the kept columns still tile the grid.
            double to = index + 1 < keptColumns.Count ? x[keptColumns[index + 1]] : x[columnCount];
            double from = index == 0 ? x[0] : x[column];
            table.MutableColumns.Add(new PdfStructuredTableColumn { From = from, To = to });
        }
        var sourceLines = new List<TextLayoutEngine.TextLine>(rowCount);
        var sourceRuns = new List<PdfTextSpan>(owned);
        var keptRows = new List<int>(rowCount);
        for (int row = 0; row < rowCount; row++) {
            context.ConsumeWork();
            bool empty = rowRuns[row].Count == 0;
            // Spacer rows between doubled rules carry nothing.
            if (empty && y[row] - y[row + 1] < 6D) continue;
            var cellsInRow = new string[keptColumns.Count];
            for (int index = 0; index < keptColumns.Count; index++) cellsInRow[index] = values[row][keptColumns[index]];
            table.MutableRows.Add(cellsInRow);
            keptRows.Add(row);
            sourceLines.Add(new TextLayoutEngine.TextLine((y[row] + y[row + 1]) / 2D, x[0], x[columnCount],
                string.Join(" ", cellsInRow), rowRuns[row]));
            sourceRuns.AddRange(rowRuns[row]);
        }
        if (table.Rows.Count < 2) return null;
        table.SourceLines = sourceLines;
        table.SourceRuns = sourceRuns;
        if (regions is not null) table.SetCellSpans(FindCellSpans(regions, closed, columnCount, keptRows, keptColumns, context));
        return table;

        static int Locate(double[] boundaries, double value, bool ascending) {
            int last = boundaries.Length - 2;
            for (int index = 0; index < last; index++) {
                if (ascending ? value < boundaries[index + 1] : value > boundaries[index + 1]) return index;
            }
            return last;
        }
    }
}
