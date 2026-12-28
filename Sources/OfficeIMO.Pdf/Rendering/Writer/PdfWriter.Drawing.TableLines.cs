namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// Collects the straight lines of one table on one page. Neighbouring rows and cells ask for the line between them
    /// twice; painting it twice makes it look heavier than a single line, because viewers smooth each layer separately.
    /// </summary>
    private sealed class TableLinePaint {
        private readonly struct Line {
            internal Line(global::OfficeIMO.OfficeColor color, bool horizontal, double edge, double thickness, double start, double end) {
                Color = color; Horizontal = horizontal; Edge = edge; Thickness = thickness; Start = start; End = end;
            }
            internal global::OfficeIMO.OfficeColor Color { get; }
            internal bool Horizontal { get; }
            /// <summary>The upper or left side of the line, in steps of the page grid.</summary>
            internal double Edge { get; }
            internal double Thickness { get; }
            internal double Start { get; }
            internal double End { get; }
        }

        private readonly List<Line> _lines = new();
        private readonly HashSet<(global::OfficeIMO.OfficeColor Color, double Width, OfficeIMO.Drawing.OfficeStrokeDashStyle Style, double Dashes, double X1, double Y1, double X2, double Y2)> _dashed = new();
        private bool _artifact;

        internal void Add(global::OfficeIMO.OfficeColor color, bool horizontal, double edge, double thickness, double start, double end, bool artifact) {
            if (end <= start) return;
            _artifact |= artifact;
            _lines.Add(new Line(color, horizontal, edge, thickness, start, end));
        }

        /// <summary>Whether a dashed line is new; its neighbour may have painted the same one already.</summary>
        internal bool AddDashed(global::OfficeIMO.OfficeColor color, double width, OfficeIMO.Drawing.OfficeStrokeDashStyle style, double[]? dashes, double x1, double y1, double x2, double y2) =>
            _dashed.Add((color, Math.Round(width, 3), style, dashes?.Sum() ?? 0D, Math.Round(x1, 2), Math.Round(y1, 2), Math.Round(x2, 2), Math.Round(y2, 2)));

        internal void Flush(StringBuilder sb, PaintGrid grid) {
            _dashed.Clear();
            if (_lines.Count == 0) return;
            var colors = new List<global::OfficeIMO.OfficeColor>();
            var visible = new Dictionary<global::OfficeIMO.OfficeColor, List<Line>>();
            foreach (Line line in _lines) {
                if (visible.ContainsKey(line.Color)) continue;
                visible.Add(line.Color, new List<Line>());
                colors.Add(line.Color);
            }

            foreach (var band in _lines.GroupBy(line => (line.Horizontal, line.Edge, line.Thickness))) AddVisible(band.ToArray(), visible);
            if (colors.Count > 1) SettleMeetings(visible);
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

        /// <summary>Leaves the place where lines of different colours meet to one of them, so the order of painting does not matter.</summary>
        private static void SettleMeetings(Dictionary<global::OfficeIMO.OfficeColor, List<Line>> visible) {
            Line[] across = visible.Values.SelectMany(lines => lines).Where(line => line.Horizontal).OrderBy(line => line.Edge).ToArray();
            Line[] down = visible.Values.SelectMany(lines => lines).Where(line => !line.Horizontal).ToArray();
            if (across.Length == 0 || down.Length == 0) return;
            foreach (List<Line> lines in visible.Values) lines.Clear();
            double thickest = across.Max(line => line.Thickness);
            var acrossGaps = new List<(double From, double To)>?[across.Length];
            foreach (Line vertical in down) {
                double right = vertical.Edge + vertical.Thickness;
                var gaps = new List<(double From, double To)>();
                for (int index = FirstFrom(across, vertical.Start - thickest); index < across.Length && across[index].Edge < vertical.End; index++) {
                    Line horizontal = across[index];
                    double lower = horizontal.Edge + horizontal.Thickness;
                    if (horizontal.Color.Equals(vertical.Color) || lower <= vertical.Start || horizontal.End <= vertical.Edge || horizontal.Start >= right) continue;
                    // A line that goes on by less than the other's thickness ends there.
                    bool starts = horizontal.Start > vertical.Edge - vertical.Thickness, ends = horizontal.End < right + vertical.Thickness;
                    bool passes = vertical.Start < horizontal.Edge - horizontal.Thickness && vertical.End > lower + horizontal.Thickness;
                    if (passes && ShowsVertical(vertical, horizontal, starts || ends))
                        (acrossGaps[index] ??= new()).Add((starts ? horizontal.Start : vertical.Edge, ends ? horizontal.End : right));
                    else gaps.Add((horizontal.Edge, lower));
                }
                AddParts(vertical, gaps, visible[vertical.Color]);
            }
            for (int index = 0; index < across.Length; index++) AddParts(across[index], acrossGaps[index], visible[across[index].Color]);
        }

        /// <summary>
        /// Which line Word shows where a vertical one goes on past a horizontal one. Where they cross, the thicker line does,
        /// otherwise the horizontal one. A horizontal line that ends there gives way, unless it is as thick and darker.
        /// Where the vertical line ends, the place always belongs to the horizontal one.
        /// </summary>
        private static bool ShowsVertical(Line vertical, Line horizontal, bool horizontalEnds) => horizontalEnds
            ? vertical.Thickness != horizontal.Thickness || !PdfCellBorderSide.IsDarker(horizontal.Color, vertical.Color)
            : vertical.Thickness > horizontal.Thickness;

        private static int FirstFrom(Line[] lines, double edge) {
            int low = 0, high = lines.Length;
            while (low < high) {
                int middle = (low + high) / 2;
                if (lines[middle].Edge < edge) low = middle + 1;
                else high = middle;
            }
            return low;
        }

        private static void AddParts(Line line, List<(double From, double To)>? gaps, List<Line> parts) {
            double start = line.Start;
            foreach ((double from, double to) in gaps?.OrderBy(gap => gap.From) ?? Enumerable.Empty<(double From, double To)>()) {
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
