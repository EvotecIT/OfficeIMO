namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    private enum LatticeSide : byte { Open, Broken, Drawn }

    /// <summary>
    /// The drawn cell of every grid cell, named by its top left one, when the drawn rules alone make the grid a table:
    /// they close every cell that holds text, merged ones included, and one column divider separates cells over several
    /// rows and a real part of the height. Boxed paragraphs, page frames and forms whose boxes each have their own width
    /// lack such a divider.
    /// </summary>
    private static int[]? FindEnclosedCells(double[] x, double[] y, List<PdfTableRuling> verticals, List<PdfTableRuling> horizontals,
        List<PdfTextSpan>?[] cells, bool inSeries, PdfUnderstandingPageContext context, out bool separateBoxes, out bool[] closed) {
        int columnCount = x.Length - 1, rowCount = y.Length - 1;
        LatticeSide[] uprights = MeasureUprights(x, y, verticals, context), levels = MeasureLevels(x, y, horizontals, context);
        CloseCutRow(levels, 0, rowCount, columnCount);
        CloseCutRow(levels, rowCount * columnCount, rowCount, columnCount);
        int[] regions = FindDrawnCells(uprights, levels, rowCount, columnCount, context);
        separateBoxes = false;
        if (!ClosesFilledCells(regions, uprights, levels, cells, rowCount, columnCount, context, out closed)) return null;
        separateBoxes = !inSeries && !DividesRows(y, uprights, regions, cells, columnCount, context);
        return separateBoxes ? null : regions;
    }

    // A page break can cut a row in two and leave both parts without a rule there. Its dividers all end at that height,
    // which is where the grid ends.
    private static void CloseCutRow(LatticeSide[] levels, int from, int rowCount, int columnCount) {
        if (rowCount < 3) return;
        for (int column = 0; column < columnCount; column++) if (levels[from + column] != LatticeSide.Open) return;
        for (int column = 0; column < columnCount; column++) levels[from + column] = LatticeSide.Drawn;
    }

    private static bool IsDrawnColumn(int[] regions, int column, int columnCount, PdfUnderstandingPageContext context) {
        int drawn = 0;
        context.ConsumeWork(regions.Length / columnCount);
        for (int cell = column; cell < regions.Length; cell += columnCount) {
            // A merged cell has the number of its top left one.
            if (regions[cell] % columnCount == column && (column == columnCount - 1 || regions[cell + 1] != regions[cell])) drawn++;
        }
        return drawn * columnCount * 2 >= regions.Length;
    }

    // Blank columns side by side are part of the table when they leave about as much room for values as the filled ones.
    private static double MinimumBlankWidth(double[] x, bool[] filledColumns) {
        var widths = new List<double>(filledColumns.Length);
        for (int column = 0; column < filledColumns.Length; column++) if (filledColumns[column]) widths.Add(x[column + 1] - x[column]);
        widths.Sort();
        return widths.Count == 0 ? 0D : widths[(widths.Count - 1) / 2] / 2D;
    }

    /// <summary>
    /// Moves the text of each merged cell to its top left cell, wherever inside it the text is set. Values that stand
    /// side by side in the columns of the other rows, or one below another on the lines of the rows beside them, are cells
    /// whose divider the producer left out.
    /// </summary>
    private static void JoinMergedCells(int[] regions, bool[] closed, List<PdfTextSpan>?[] cells, double[] x,
        Dictionary<PdfTextSpan, PdfTextSpan> fragments, PdfUnderstandingPageContext context) {
        int columnCount = x.Length - 1;
        var merged = new Dictionary<int, MergedCell>();
        for (int cell = 0; cell < cells.Length; cell++) {
            context.ConsumeWork();
            if (cells[cell] is null) continue;
            if (!merged.TryGetValue(regions[cell], out MergedCell? region)) merged.Add(regions[cell], region = new MergedCell(columnCount));
            region.Cells.Add(cell);
        }
        // Text can fill its column up to the next one. Wider gaps in other rows tell that a boundary parts values there too.
        var parts = new bool[columnCount];
        foreach (MergedCell region in merged.Values) {
            if (region.Cells.Count > 1) MeasureColumns(region, parts);
        }
        // Moving the text of one cell hides which lines its neighbours stand on.
        foreach (KeyValuePair<int, MergedCell> entry in merged) {
            entry.Value.Stacked = entry.Value.Cells.Count > 1 && FollowsNeighbouringRows(entry.Key, entry.Value.Cells);
        }
        foreach (KeyValuePair<int, MergedCell> entry in merged) {
            MergedCell region = entry.Value;
            if (region.Cells.Count == 1 && region.Cells[0] == entry.Key) continue;
            int top = entry.Key / columnCount, left = entry.Key % columnCount;
            foreach (int cell in region.Cells) {
                int column = left;
                for (int boundary = left + 1; boundary <= cell % columnCount; boundary++) {
                    if (!region.Crossed[boundary] && (region.Apart[boundary] || region.Close[boundary] && parts[boundary])) column = boundary;
                }
                int target = (region.Stacked ? cell / columnCount : top) * columnCount + column;
                if (target == cell) continue;
                if (cells[target] is { } joined) joined.AddRange(cells[cell]!);
                else cells[target] = cells[cell];
                cells[cell] = null;
            }
        }
        // Rows that were found in a merged cell are cells of their own.
        for (int cell = 0; cell < regions.Length; cell++) {
            context.ConsumeWork();
            if (merged.TryGetValue(regions[cell], out MergedCell? region) && region.Stacked) {
                int first = cell / columnCount * columnCount + regions[cell] % columnCount;
                closed[first] = closed[regions[cell]];
                regions[cell] = first;
            }
        }

        // Finds the column boundaries the text of a merged cell runs over, and those with a gap in some line of it.
        void MeasureColumns(MergedCell region, bool[] parts) {
            var runs = new List<(double Start, double End, PdfTextSpan Run)>();
            foreach (int cell in region.Cells) {
                foreach (PdfTextSpan run in cells[cell]!) {
                    context.ConsumeWork();
                    if (IsQuarterTurned(run)) runs.Add((run.X, run.X, run));
                    else if (fragments.ContainsKey(run)) runs.Add((run.X, run.X + run.LogicalLayoutAdvance, run));
                    else {
                        (double start, double end, _) = VisibleExtent(run, x);
                        runs.Add((start, ClipEnd(run, end), run));
                    }
                }
            }
            runs.Sort(static (first, second) => {
                int line = second.Run.Y.CompareTo(first.Run.Y);
                return line != 0 ? line : first.Start.CompareTo(second.Start);
            });
            for (int first = 0; first < runs.Count;) {
                int last = first + 1;
                while (last < runs.Count && runs[last - 1].Run.Y - runs[last].Run.Y <= LatticeBaselineTolerance) last++;
                runs.Sort(first, last - first, s_runStartOrder);
                double reach = double.MinValue;
                for (int index = first; index < last; index++) {
                    (double start, double end, PdfTextSpan run) = runs[index];
                    // Justified text stretches its spaces, and the lines of a turned label stand side by side.
                    double space = run.FontSize * (IsQuarterTurned(run) ? 2D : 1D);
                    for (int boundary = 1; boundary < columnCount; boundary++) {
                        context.ConsumeWork();
                        if (start < x[boundary] - LatticeAxisTolerance && end > x[boundary] + LatticeAxisTolerance) region.Crossed[boundary] = true;
                        if (index == first || reach > x[boundary] + LatticeAxisTolerance || start < x[boundary] - LatticeAxisTolerance) continue;
                        if (start - reach > space) region.Apart[boundary] = parts[boundary] = true;
                        else region.Close[boundary] = true;
                    }
                    reach = Math.Max(reach, end);
                }
                first = last;
            }
        }

        // Every value is one line, on the line its own row starts with. It is too far from the next one to be a paragraph,
        // or each of three rows and more has a line that ends although the next word had room beside it, and only a figure
        // next to it: rows with names of their own stand beside the name of their group.
        bool FollowsNeighbouringRows(int region, List<int> members) {
            bool close = false;
            int previousRow = members[0] / columnCount;
            if (members[members.Count - 1] / columnCount == previousRow) return false;
            double previous = double.MaxValue;
            foreach (int cell in members) {
                double line = cells[cell]!.Max(static run => run.Y);
                if (line - cells[cell]!.Min(static run => run.Y) > LatticeBaselineTolerance) return false;
                close |= cell / columnCount != previousRow && previous - line <= cells[cell]!.Max(static run => run.FontSize) * MaximumParagraphLeading;
                previousRow = cell / columnCount;
                previous = line;
                bool beside = false;
                int start = cell / columnCount * columnCount;
                for (int other = start; other < start + columnCount && !beside; other++) {
                    context.ConsumeWork();
                    if (regions[other] == region || cells[other] is not { } runs) continue;
                    beside = Math.Abs(runs.Max(static run => run.Y) - line) <= LatticeBaselineTolerance;
                }
                if (!beside) return false;
            }
            return !close || BreaksFreely(region, members);
        }

        bool BreaksFreely(int region, List<int> members) {
            int left = region % columnCount, right = left + 1, rows = 1;
            while (right < columnCount && regions[region + right - left] == region) right++;
            while (region + rows * columnCount < regions.Length && regions[region + rows * columnCount] == region) rows++;
            if (rows < 3) return false;
            for (int row = 0; row < rows; row++) {
                List<PdfTextSpan>? next = null;
                for (int column = right; column < columnCount && next is null; column++) {
                    context.ConsumeWork();
                    next = cells[region + row * columnCount + column - left];
                }
                if (next is null) return false;
                string value = string.Concat(next.OrderBy(static run => run.X).Select(static run => run.Text)).Trim();
                if (value.Length > 1 && !IsFigure(value)) return false;
            }
            var runs = new List<PdfTextSpan>();
            foreach (int cell in members) runs.AddRange(cells[cell]!);
            List<TextLayoutEngine.TextLine> lines = TextLayoutEngine.BuildLines(runs, context.LayoutOptions.ToEngineOptions(), context.ConsumeWorkCallback, context.CancellationCheck);
            if (lines.Count != rows) return false;
            for (int index = 0; index + 1 < lines.Count; index++) {
                if (WrapsInto(lines[index], lines[index + 1], x[left], x[right])) return false;
            }
            return true;
        }
    }

    /// <summary>The drawn cells that take up several of the kept rows or columns.</summary>
    private static List<PdfTableCellSpan> FindCellSpans(int[] regions, bool[] closed, int columnCount, List<int> keptRows, List<int> keptColumns,
        PdfUnderstandingPageContext context) {
        // The last cell of a closed region is its bottom right one.
        var last = new Dictionary<int, int>();
        for (int cell = 0; cell < regions.Length; cell++) {
            context.ConsumeWork();
            if (cell != regions[cell] && closed[regions[cell]]) last[regions[cell]] = cell;
        }
        var spans = new List<PdfTableCellSpan>();
        foreach (KeyValuePair<int, int> region in last) {
            context.ConsumeWork();
            int row = FirstFrom(keptRows, region.Key / columnCount), column = FirstFrom(keptColumns, region.Key % columnCount);
            int rowSpan = FirstFrom(keptRows, region.Value / columnCount + 1) - row;
            int columnSpan = FirstFrom(keptColumns, region.Value % columnCount + 1) - column;
            if (rowSpan > 0 && columnSpan > 0 && (rowSpan > 1 || columnSpan > 1)) spans.Add(new PdfTableCellSpan(row, column, rowSpan, columnSpan));
        }
        return spans;

        static int FirstFrom(List<int> kept, int index) {
            int position = kept.BinarySearch(index);
            return position < 0 ? ~position : position;
        }
    }

    private const double MaximumParagraphLeading = 1.6D;
    private static readonly Comparer<(double Start, double End, PdfTextSpan Run)> s_runStartOrder =
        Comparer<(double Start, double End, PdfTextSpan Run)>.Create(static (first, second) => first.Start.CompareTo(second.Start));

    /// <summary>The filled grid cells of one drawn cell, and what its text says about the column boundaries inside it.</summary>
    private sealed class MergedCell {
        internal MergedCell(int columnCount) {
            Crossed = new bool[columnCount];
            Apart = new bool[columnCount];
            Close = new bool[columnCount];
        }

        internal List<int> Cells { get; } = new List<int>();
        /// <summary>Its lines are values on the lines of the rows beside them.</summary>
        internal bool Stacked { get; set; }
        internal bool[] Crossed { get; }
        internal bool[] Apart { get; }
        internal bool[] Close { get; }
    }

    // Two rows are a table when all their cells hold text, one row is divided and the page goes on around them.
    private static bool IsFilledPair(double[] y, int[] regions, bool[] filled, int columnCount, PdfUnderstandingPageContext context) =>
        y.Length == 3 && y[0] - y[2] < context.Height / 2D && regions[0] == regions[columnCount - 1] &&
        Array.TrueForAll(regions, region => filled[region]);

    private static bool DividesRows(double[] y, LatticeSide[] uprights, int[] regions, List<PdfTextSpan>?[] cells, int columnCount, PdfUnderstandingPageContext context) {
        int rowCount = y.Length - 1;
        var filled = new bool[regions.Length];
        for (int cell = 0; cell < regions.Length; cell++) filled[regions[cell]] |= cells[cell] is not null;
        context.ConsumeWork(regions.Length);
        if (IsFilledPair(y, regions, filled, columnCount, context)) return true;
        double height = y[0] - y[rowCount];
        for (int boundary = 1; boundary < columnCount; boundary++) {
            int left = 0, right = 0, previousLeft = -1, previousRight = -1, rows = 0, filledLeft = 0, filledRight = 0;
            double divided = 0D;
            for (int row = 0; row < rowCount; row++) {
                context.ConsumeWork();
                if (uprights[row * (columnCount + 1) + boundary] != LatticeSide.Drawn) continue;
                divided += y[row] - y[row + 1];
                rows++;
                int leftRegion = regions[row * columnCount + boundary - 1], rightRegion = regions[row * columnCount + boundary];
                if (leftRegion != previousLeft) {
                    left++;
                    if (filled[leftRegion]) filledLeft++;
                }
                if (rightRegion != previousRight) {
                    right++;
                    if (filled[rightRegion]) filledRight++;
                }
                previousLeft = leftRegion;
                previousRight = rightRegion;
            }
            // The space between boxes that lines connect is no column.
            if (Math.Min(filledLeft, filledRight) >= 1 && rowCount >= MinimumRowsOfForm && !HasFrame()) return true;
            if (Math.Max(filledLeft, filledRight) >= 2 && (divided >= height * MinimumDividedShare || Math.Min(left, right) >= 2 && rows * 3 >= rowCount && (height < context.Height / 2D || !HasFrame()))) return true;
        }
        return false;

        // One row that takes most of the height can be a frame around the page's content or the space of a chart. In a
        // grid that takes less than half the page it can also hold the notes below a table's column headings.
        bool HasFrame() {
            for (int row = 0; row < rowCount; row++) {
                if (y[row] - y[row + 1] > height / 2D) return true;
            }
            return false;
        }
    }

    /// <summary>
    /// The rules of a grid without the boxes drawn inside its cells, or null without any. Inside a grid every rule ends
    /// at one that passes by; two rules that end at each other are the corner of a box of its own.
    /// </summary>
    private static (List<PdfTableRuling> Horizontal, List<PdfTableRuling> Vertical)? RemoveNestedBoxes(List<PdfTableRuling> horizontals,
        List<PdfTableRuling> verticals, PdfUnderstandingPageContext context) {
        const int MaximumPasses = 8;
        if (horizontals.Count < 2 || verticals.Count < 2) return null;
        double left = Math.Min(horizontals.Min(static rule => rule.Left), verticals.Min(static rule => rule.Left));
        double right = Math.Max(horizontals.Max(static rule => rule.Right), verticals.Max(static rule => rule.Left));
        double bottom = Math.Min(verticals.Min(static rule => rule.Bottom), horizontals.Min(static rule => rule.Top));
        double top = Math.Max(verticals.Max(static rule => rule.Top), horizontals.Max(static rule => rule.Top));
        var removed = new List<PdfTableRuling>();
        List<PdfTableRuling> across = horizontals, down = verticals;
        for (int pass = 0; pass < MaximumPasses; pass++) {
            // The corners show the boxes; the rules that ended at a side of one go with it.
            List<PdfTableRuling> besideAcross = pass == 0 ? down : removed.Where(static rule => !rule.Horizontal).ToList();
            List<PdfTableRuling> besideDown = pass == 0 ? across : removed.Where(static rule => rule.Horizontal).ToList();
            var dropped = new HashSet<PdfTableRuling>(across.Where(rule => IsLoose(rule.Left, rule.Top, down, besideAcross) || IsLoose(rule.Right, rule.Top, down, besideAcross))
                .Concat(down.Where(rule => IsLoose(rule.Left, rule.Top, across, besideDown) || IsLoose(rule.Left, rule.Bottom, across, besideDown))));
            if (dropped.Count == 0) break;
            across = across.Where(rule => !dropped.Contains(rule)).ToList();
            down = down.Where(rule => !dropped.Contains(rule)).ToList();
            removed.AddRange(dropped);
        }
        return removed.Count == 0 ? null : (across, down);

        // Whether an end inside the grid meets one of the given rules, but none that passes by.
        bool IsLoose(double x, double y, List<PdfTableRuling> crossing, List<PdfTableRuling> beside) {
            // Corners on the outline belong to the grid itself.
            if (x <= left + LatticeMinimumCellSize || x >= right - LatticeMinimumCellSize || y <= bottom + LatticeMinimumCellSize || y >= top - LatticeMinimumCellSize) return false;
            context.ConsumeWork(crossing.Count + beside.Count + 1L);
            return beside.Exists(rule => Reaches(rule, x, y, LatticeTouchTolerance, LatticeTouchTolerance)) &&
                !crossing.Exists(rule => Reaches(rule, x, y, -LatticeTouchTolerance, LatticeAxisTolerance));
        }

        static bool Reaches(PdfTableRuling rule, double x, double y, double margin, double distance) => rule.Horizontal
            ? Math.Abs(rule.Top - y) <= distance && rule.Left < x + margin && rule.Right > x - margin
            : Math.Abs(rule.Left - x) <= distance && rule.Bottom < y + margin && rule.Top > y - margin;
    }

    /// <summary>
    /// The horizontal rules completed below headings that have none: a divider that starts partway down a row parts only
    /// the cells from there on, so a cell ends at that height. Null when every divider starts at a rule.
    /// </summary>
    private static List<PdfTableRuling>? CloseHeadings(List<PdfTableRuling> horizontals, List<PdfTableRuling> verticals, PdfUnderstandingPageContext context) {
        List<PdfTableRuling>? completed = null;
        foreach (PdfTableRuling divider in verticals) {
            context.ConsumeWork(horizontals.Count + verticals.Count + 1L);
            double x = divider.Left, y = divider.Top;
            if (horizontals.Exists(rule => Math.Abs(rule.Top - y) <= LatticeMinimumCellSize && rule.Left <= x + LatticeTouchTolerance && rule.Right >= x - LatticeTouchTolerance)) continue;
            double left = double.MinValue, right = double.MaxValue;
            foreach (PdfTableRuling side in verticals) {
                if (side.Top < y + LatticeMinimumCellSize || side.Bottom > y - LatticeMinimumCellSize) continue;
                if (side.Left < x - LatticeMinimumCellSize) left = Math.Max(left, side.Left);
                else if (side.Left > x + LatticeMinimumCellSize) right = Math.Min(right, side.Left);
            }
            if (left == double.MinValue || right == double.MaxValue) continue;
            (completed ??= new List<PdfTableRuling>(horizontals)).Add(new PdfTableRuling(left, y, right, y));
        }
        return completed;
    }

    /// <summary>
    /// Makes one boundary of two so close together that no text fits between them when no row has a divider at both: some
    /// rows of a merged column are drawn a little wider than others.
    /// </summary>
    private static double[] JoinShiftedDividers(double[] x, List<PdfTableRuling> verticals, PdfUnderstandingPageContext context) {
        List<double>? joined = null;
        for (int index = 1; index + 2 < x.Length; index++) {
            if (x[index + 1] - x[index] >= 2D * LatticeMinimumCellSize) continue;
            context.ConsumeWork(verticals.Count);
            List<PdfTableRuling> first = Near(x[index]), second = Near(x[index + 1]);
            context.ConsumeWork((long)first.Count * second.Count + 1L);
            if (first.Exists(rule => second.Exists(other => Math.Min(rule.Top, other.Top) - Math.Max(rule.Bottom, other.Bottom) > LatticeMinimumCellSize))) continue;
            joined ??= new List<double>(x);
            joined.Remove(x[index]);
            joined[joined.IndexOf(x[index + 1])] = (x[index] + x[index + 1]) / 2D;
            index++;
        }
        return joined?.ToArray() ?? x;

        List<PdfTableRuling> Near(double boundary) => verticals.FindAll(rule => Math.Abs(rule.Left - boundary) < LatticeMinimumCellSize / 2D);
    }

    /// <summary>Drops the grids that lie inside another one with closed cells: their text is that cell's text.</summary>
    private static void RemoveNestedGrids(List<PdfStructuredTable> grids, PdfUnderstandingPageContext context) {
        if (grids.Count < 2) return;
        context.ConsumeWork((long)grids.Count * grids.Count);
        grids.RemoveAll(inner => grids.Exists(outer => !ReferenceEquals(outer, inner) && outer.HasClosedCells &&
            outer.YTop >= inner.YTop && outer.YBottom <= inner.YBottom && outer.Columns[0].From <= inner.Columns[0].From &&
            outer.Columns[outer.Columns.Count - 1].To >= inner.Columns[inner.Columns.Count - 1].To &&
            outer.YTop - outer.YBottom > inner.YTop - inner.YBottom));
    }

    // Boxes stacked between the same borders in this number are the rows of a table, also when one alone has columns.
    private const int MinimumRowsOfForm = 5;
    // A title block in the corner of a page frame divides less of it than this.
    private const double MinimumDividedShare = 0.25D;

    /// <summary>The left side of every cell and the right side of the last one, row by row.</summary>
    private static LatticeSide[] MeasureUprights(double[] x, double[] y, List<PdfTableRuling> verticals, PdfUnderstandingPageContext context) {
        int stride = x.Length, rowCount = y.Length - 1;
        var covered = new double[rowCount * stride];
        foreach (PdfTableRuling rule in verticals) {
            context.ConsumeWork();
            int boundary = NearestBoundary(x, rule.Left, ascending: true);
            if (boundary < 0) continue;
            for (int row = FirstCell(y, rule.Top, ascending: false); row < rowCount && y[row] > rule.Bottom; row++) {
                context.ConsumeWork();
                covered[row * stride + boundary] += Math.Max(0D, Math.Min(rule.Top, y[row]) - Math.Max(rule.Bottom, y[row + 1]));
            }
        }
        var sides = new LatticeSide[covered.Length];
        for (int index = 0; index < sides.Length; index++) sides[index] = Classify(covered[index], y[index / stride] - y[index / stride + 1]);
        return sides;
    }

    /// <summary>The top side of every cell and the bottom side of the last row, boundary by boundary.</summary>
    private static LatticeSide[] MeasureLevels(double[] x, double[] y, List<PdfTableRuling> horizontals, PdfUnderstandingPageContext context) {
        int columnCount = x.Length - 1;
        var covered = new double[y.Length * columnCount];
        foreach (PdfTableRuling rule in horizontals) {
            context.ConsumeWork();
            int boundary = NearestBoundary(y, rule.Top, ascending: false);
            if (boundary < 0) continue;
            for (int column = FirstCell(x, rule.Left, ascending: true); column < columnCount && x[column] < rule.Right; column++) {
                context.ConsumeWork();
                covered[boundary * columnCount + column] += Math.Max(0D, Math.Min(rule.Right, x[column + 1]) - Math.Max(rule.Left, x[column]));
            }
        }
        var sides = new LatticeSide[covered.Length];
        for (int index = 0; index < sides.Length; index++) sides[index] = Classify(covered[index], x[index % columnCount + 1] - x[index % columnCount]);
        return sides;
    }

    // A side is drawn up to the joints at its ends, or open but for the joints of crossing rules. Other paint may
    // hide up to a tenth of a drawn side; a rule that stops partway bounds neither cell.
    private static LatticeSide Classify(double covered, double length) =>
        covered >= Math.Max(Math.Min(length - 2D * LatticeTouchTolerance, length * 0.9D), length / 2D) ? LatticeSide.Drawn :
        covered <= 2D * LatticeTouchTolerance ? LatticeSide.Open : LatticeSide.Broken;

    private static int NearestBoundary(double[] boundaries, double value, bool ascending) {
        int cell = FirstCell(boundaries, value, ascending);
        double distance = Math.Abs(boundaries[cell] - value), next = Math.Abs(boundaries[cell + 1] - value);
        if (Math.Min(distance, next) > LatticeMinimumCellSize) return -1;
        return distance <= next ? cell : cell + 1;
    }

    /// <summary>The cell between two boundaries that holds a coordinate, or the outermost one beside it.</summary>
    private static int FirstCell(double[] boundaries, double value, bool ascending) {
        int low = 0, high = boundaries.Length - 2;
        while (low < high) {
            int middle = (low + high) / 2;
            if (ascending ? value < boundaries[middle + 1] : value > boundaries[middle + 1]) high = middle;
            else low = middle + 1;
        }
        return low;
    }

    /// <summary>Joins grid cells no rule separates, so that each drawn cell, merged or not, has one number.</summary>
    private static int[] FindDrawnCells(LatticeSide[] uprights, LatticeSide[] levels, int rowCount, int columnCount, PdfUnderstandingPageContext context) {
        var parent = new int[rowCount * columnCount];
        for (int cell = 0; cell < parent.Length; cell++) parent[cell] = cell;
        context.ConsumeWork(parent.Length);
        for (int row = 0; row < rowCount; row++) {
            for (int column = 0; column < columnCount; column++) {
                int cell = row * columnCount + column;
                if (column > 0 && uprights[row * (columnCount + 1) + column] == LatticeSide.Open) Join(cell, cell - 1);
                if (row > 0 && levels[cell] == LatticeSide.Open) Join(cell, cell - columnCount);
            }
        }
        for (int cell = 0; cell < parent.Length; cell++) parent[cell] = Find(cell);
        return parent;

        void Join(int first, int second) {
            first = Find(first);
            second = Find(second);
            // The top left cell stands for the whole drawn cell.
            if (first < second) parent[second] = first;
            else parent[first] = second;
        }

        int Find(int cell) {
            while (parent[cell] != cell) cell = parent[cell] = parent[parent[cell]];
            return cell;
        }
    }

    /// <summary>
    /// Whether every drawn cell with text is a rectangle with a rule along each side. Empty cells may stay open:
    /// a table whose heading starts above its second column has none around its corner.
    /// </summary>
    private static bool ClosesFilledCells(int[] regions, LatticeSide[] uprights, LatticeSide[] levels, List<PdfTextSpan>?[] cells,
        int rowCount, int columnCount, PdfUnderstandingPageContext context, out bool[] closed) {
        closed = new bool[regions.Length];
        var filled = new bool[regions.Length];
        var last = new int[regions.Length];
        var size = new int[regions.Length];
        for (int cell = 0; cell < regions.Length; cell++) {
            int region = regions[cell];
            closed[region] = true;
            filled[region] |= cells[cell] is not null;
            last[region] = cell;
            size[region]++;
        }
        context.ConsumeWork(regions.Length);
        for (int cell = 0; cell < regions.Length; cell++) {
            int region = regions[cell];
            if (!closed[region]) continue;
            int row = cell / columnCount, column = cell % columnCount;
            int top = region / columnCount, left = region % columnCount, bottom = last[region] / columnCount, right = last[region] % columnCount;
            int upright = row * (columnCount + 1) + column;
            if (column < left || column > right || (bottom - top + 1) * (right - left + 1) != size[region] ||
                uprights[upright] != (column == left ? LatticeSide.Drawn : LatticeSide.Open) ||
                uprights[upright + 1] != (column == right ? LatticeSide.Drawn : LatticeSide.Open) ||
                levels[cell] != (row == top ? LatticeSide.Drawn : LatticeSide.Open) ||
                levels[cell + columnCount] != (row == bottom ? LatticeSide.Drawn : LatticeSide.Open)) {
                if (filled[region]) return false;
                closed[region] = false;
            }
        }
        return true;
    }
}
