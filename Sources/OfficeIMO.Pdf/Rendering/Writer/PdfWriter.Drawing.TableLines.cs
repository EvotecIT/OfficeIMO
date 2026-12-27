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
