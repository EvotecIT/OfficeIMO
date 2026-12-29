namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// Collects the straight lines of one table on one page. Neighbouring rows and cells ask for the line between them
    /// twice; painting it twice makes it look heavier than a single line, because viewers smooth each layer separately.
    /// </summary>
    private sealed class TableLinePaint {
        private sealed class Line {
            internal Line(global::OfficeIMO.OfficeColor color, bool horizontal, double edge, double thickness, double start, double end) {
                Color = color; Horizontal = horizontal; Edge = edge; Thickness = thickness; Start = start; End = end;
            }
            internal global::OfficeIMO.OfficeColor Color { get; }
            internal bool Horizontal { get; }
            /// <summary>The upper or left side of the line, in steps of the page grid.</summary>
            internal double Edge { get; }
            internal double Thickness { get; }
            internal double Start { get; set; }
            internal double End { get; set; }
            /// <summary>The parts that belong to a line across this one.</summary>
            internal List<(double From, double To)>? Gaps { get; set; }
        }

        private readonly List<Line> _lines = new();
        private readonly HashSet<(global::OfficeIMO.OfficeColor Color, double Width, OfficeIMO.Drawing.OfficeStrokeDashStyle Style, double Dashes, double X1, double Y1, double X2, double Y2)> _dashed = new();
        private readonly StringBuilder _dashedContent = new();
        private bool _artifact;

        internal void Add(global::OfficeIMO.OfficeColor color, bool horizontal, double edge, double thickness, double start, double end, bool artifact) {
            if (end <= start) return;
            _artifact |= artifact;
            _lines.Add(new Line(color, horizontal, edge, thickness, start, end));
        }

        /// <summary>
        /// Whether a dashed line is new; its neighbour may have asked for the same one already. A new one is written to
        /// <paramref name="sb"/>, which waits like the solid lines for the shading of the rows below.
        /// </summary>
        internal bool TryAddDashed(ref StringBuilder sb, global::OfficeIMO.OfficeColor color, double width, OfficeIMO.Drawing.OfficeStrokeDashStyle style, double[]? dashes, double x1, double y1, double x2, double y2) {
            sb = _dashedContent;
            return _dashed.Add((color, Math.Round(width, 3), style, dashes?.Sum() ?? 0D, Math.Round(x1, 2), Math.Round(y1, 2), Math.Round(x2, 2), Math.Round(y2, 2)));
        }

        internal void Flush(StringBuilder sb, PaintGrid grid) {
            _dashed.Clear();
            sb.Append(_dashedContent);
            _dashedContent.Clear();
            if (_lines.Count == 0) return;
            var colors = new List<global::OfficeIMO.OfficeColor>();
            var visible = new Dictionary<global::OfficeIMO.OfficeColor, List<Line>>();
            foreach (Line line in _lines) {
                if (visible.ContainsKey(line.Color)) continue;
                visible.Add(line.Color, new List<Line>());
                colors.Add(line.Color);
            }

            foreach (var band in _lines.GroupBy(line => (line.Horizontal, line.Edge, line.Thickness))) AddVisible(band.ToArray(), visible);
            SettleMeetings(visible);
            AppendArtifactBegin(sb, _artifact);
            // One path per colour, so crossing lines count once as well.
            foreach (global::OfficeIMO.OfficeColor color in colors) {
                if (visible[color].Count == 0) continue;
                ContentStreamBuilder content = new ContentStreamBuilder(sb).SaveState().FillColor(color);
                for (int index = 0; index < visible[color].Count; index++) {
                    Line line = visible[color][index];
                    if (index > 0) content.PathSeparator();
                    if (line.Horizontal) grid.AppendRectangle(content, line.Start, line.Edge, line.End, line.Edge + line.Thickness);
                    else grid.AppendRectangle(content, line.Edge, line.Start, line.Edge + line.Thickness, line.End);
                }
                content.FillPath().RestoreState();
            }
            AppendArtifactEnd(sb, _artifact);
            _lines.Clear();
            _artifact = false;
        }

        /// <summary>Joins the pieces of lines in the same place. Where colours differ, the one painted last stays.</summary>
        private static void AddVisible(Line[] band, Dictionary<global::OfficeIMO.OfficeColor, List<Line>> visible) {
            Line first = band[0];
            bool sameColor = band.All(line => line.Color.Equals(first.Color));
            if (sameColor) {
                Array.Sort(band, (left, right) => left.Start.CompareTo(right.Start));
                double start = band[0].Start, end = band[0].End;
                foreach (Line line in band) {
                    if (line.Start > end) {
                        visible[first.Color].Add(new Line(first.Color, first.Horizontal, first.Edge, first.Thickness, start, end));
                        start = line.Start;
                    }
                    end = Math.Max(end, line.End);
                }
                visible[first.Color].Add(new Line(first.Color, first.Horizontal, first.Edge, first.Thickness, start, end));
                return;
            }

            double[] stops = band.Select(line => line.Start).Concat(band.Select(line => line.End)).Distinct().OrderBy(stop => stop).ToArray();
            var owners = new int[stops.Length - 1];
            for (int index = 0; index < band.Length; index++) {
                int from = Array.BinarySearch(stops, band[index].Start), to = Array.BinarySearch(stops, band[index].End);
                for (int part = from; part < to; part++) owners[part] = index + 1;
            }
            for (int part = 0; part < owners.Length;) {
                int next = part + 1;
                if (owners[part] == 0) { part = next; continue; }
                global::OfficeIMO.OfficeColor color = band[owners[part] - 1].Color;
                while (next < owners.Length && owners[next] > 0 && band[owners[next] - 1].Color.Equals(color)) next++;
                visible[color].Add(new Line(color, first.Horizontal, first.Edge, first.Thickness, stops[part], stops[next]));
                part = next;
            }
        }

        /// <summary>
        /// Fills the place where lines meet like Word: one of them takes all of it, however far each of them reached, and the
        /// others end at its sides. A vertical line that meets no horizontal one ends at the top of the lines between its rows,
        /// or at their bottom when another vertical line follows it.
        /// </summary>
        private static void SettleMeetings(Dictionary<global::OfficeIMO.OfficeColor, List<Line>> visible) {
            List<List<Line>> rows = Group(visible, horizontal: true), columns = Group(visible, horizontal: false);
            var fills = new List<Line>();
            foreach (List<Line> row in rows) {
                double rowTop = row.Min(line => line.Edge), rowBottom = row.Max(line => line.Edge + line.Thickness);
                foreach (List<Line> column in columns) {
                    (Line? up, Line? down) = FindArms(column, rowTop, rowBottom);
                    if (up == null && down == null) continue;
                    double x1 = Math.Min(up?.Edge ?? double.MaxValue, down?.Edge ?? double.MaxValue);
                    double x2 = Math.Max(up?.Edge + up?.Thickness ?? 0D, down?.Edge + down?.Thickness ?? 0D);
                    (Line? left, Line? right) = FindArms(row, x1, x2);
                    if (left == null && right == null) {
                        if (up == down) continue;
                        if (up != null) up.End = down != null ? rowBottom : rowTop;
                        if (down != null) down.Start = up != null ? rowBottom : rowTop;
                        continue;
                    }
                    Line owner = ChooseOwner(left, right, up, down);
                    double y1 = Math.Min(left?.Edge ?? double.MaxValue, right?.Edge ?? double.MaxValue);
                    double y2 = Math.Max(left?.Edge + left?.Thickness ?? 0D, right?.Edge + right?.Thickness ?? 0D);
                    double ownerEnd = owner.Edge + owner.Thickness;
                    if (owner.Horizontal && ownerEnd < y2) {
                        // Only where lines cross does a thinner line take the height of a thicker one.
                        if (up == null || down == null) y2 = ownerEnd;
                        else fills.Add(new Line(owner.Color, horizontal: true, ownerEnd, y2 - ownerEnd, x1, x2));
                    }
                    Settle(left, right, owner, x1, x2);
                    Settle(up, down, owner, y1, y2);
                }
            }
            foreach (List<Line> lines in visible.Values) {
                Line[] whole = lines.ToArray();
                lines.Clear();
                foreach (Line line in whole) AddParts(line, lines);
            }
            foreach (Line fill in fills) visible[fill.Color].Add(fill);
        }

        /// <summary>The lines of one direction, grouped by the boundary between rows or columns they lie on.</summary>
        private static List<List<Line>> Group(Dictionary<global::OfficeIMO.OfficeColor, List<Line>> visible, bool horizontal) {
            var groups = new List<List<Line>>();
            double end = double.NegativeInfinity;
            foreach (Line line in visible.Values.SelectMany(lines => lines).Where(line => line.Horizontal == horizontal).OrderBy(line => line.Edge)) {
                if (line.Edge >= end) groups.Add(new List<Line>());
                groups[groups.Count - 1].Add(line);
                end = Math.Max(end, line.Edge + line.Thickness);
            }
            return groups;
        }

        /// <summary>The lines that come to a place from before and from after it, which is the same one where it goes on.</summary>
        private static (Line? Before, Line? After) FindArms(List<Line> lines, double from, double to) {
            Line? before = null, after = null;
            foreach (Line line in lines) {
                // Rounding can leave a line one step short.
                if (line.Start > to + 1D || line.End < from - 1D) continue;
                if (line.Start < from - 1D && !(before?.Thickness >= line.Thickness)) before = line;
                if (line.End > to + 1D && !(after?.Thickness >= line.Thickness)) after = line;
            }
            return (before, after);
        }

        /// <summary>
        /// The line that takes the place where the given ones meet, measured in Word. Corners belong to the horizontal line, and
        /// of two horizontal lines to the right one, unless only the left one is as thick as the vertical line, or both are and
        /// the right one is not darker. A vertical line of one width that goes on past a horizontal one takes the place where the
        /// other one ends, unless that is as thick and darker, or where it is the thicker one.
        /// </summary>
        private static Line ChooseOwner(Line? left, Line? right, Line? up, Line? down) {
            bool crossing = up != null && down != null;
            bool passes = crossing && up!.Thickness == down!.Thickness;
            bool level = left != null && right != null && left.Thickness == right.Thickness;
            Line horizontal = (left ?? right)!;
            if (left != null && right != null) {
                double thickness = (up ?? down)!.Thickness;
                bool rightIsDarker = PdfCellBorderSide.IsDarker(right.Color, left.Color);
                if (crossing && !passes) horizontal = right.Thickness > left.Thickness || level && rightIsDarker ? right : left;
                else horizontal = left.Thickness == thickness && (!level || !crossing && !rightIsDarker) ? left : right;
            }
            if (!passes) return horizontal;
            return (level ? up!.Thickness > horizontal.Thickness
                : up!.Thickness != horizontal.Thickness || !PdfCellBorderSide.IsDarker(horizontal.Color, up.Color)) ? up : horizontal;
        }

        /// <summary>Lets the lines of one direction reach into the place where they meet others, or end at its sides.</summary>
        private static void Settle(Line? before, Line? after, Line owner, double from, double to) {
            if (before != null && before == after) {
                if (!before.Color.Equals(owner.Color)) (before.Gaps ??= new()).Add((from, to));
                return;
            }
            // Other lines end at the sides of the place, or anywhere inside it when they look like its owner.
            bool Joins(Line line) => line.Color.Equals(owner.Color) && (line.Horizontal != owner.Horizontal || line.Thickness <= owner.Thickness);
            if (before != null) before.End = before == owner ? to : Joins(before) ? Math.Min(Math.Max(before.End, from), to) : from;
            if (after != null) after.Start = after == owner ? from : Joins(after) ? Math.Max(Math.Min(after.Start, to), from) : to;
        }

        private static void AddParts(Line line, List<Line> parts) {
            double start = line.Start;
            foreach ((double from, double to) in line.Gaps?.OrderBy(gap => gap.From) ?? Enumerable.Empty<(double From, double To)>()) {
                if (from > start) parts.Add(new Line(line.Color, line.Horizontal, line.Edge, line.Thickness, start, from));
                start = Math.Max(start, to);
            }
            if (line.End > start) parts.Add(new Line(line.Color, line.Horizontal, line.Edge, line.Thickness, start, line.End));
        }
    }

    private sealed partial class LayoutContext {
        private TableLinePaint? tableLines;

        private PaintGrid? TableGrid => Grid is { } grid ? grid with { Lines = tableLines } : null;

        /// <summary>Collects table lines until the scope closes. A table inside a cell paints its own.</summary>
        private TableLineScope CollectTableLines() => new(this);

        private void FlushTableLines() {
            if (tableLines != null && Grid is { } grid) tableLines.Flush(sb, grid);
        }

        private sealed class TableLineScope : IDisposable {
            private readonly LayoutContext _context;
            private readonly TableLinePaint? _outer;

            internal TableLineScope(LayoutContext context) {
                _context = context;
                _outer = context.tableLines;
                context.tableLines = context.Grid == null ? null : new TableLinePaint();
            }

            public void Dispose() {
                _context.FlushTableLines();
                _context.tableLines = _outer;
            }
        }
    }
}
