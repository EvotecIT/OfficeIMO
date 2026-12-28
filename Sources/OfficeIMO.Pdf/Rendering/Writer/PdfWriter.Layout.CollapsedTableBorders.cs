namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>Resolves source cell rules only against neighbours painted in the same physical table frame.</summary>
    private sealed class CollapsedTableBorders {
        private sealed class Edge {
            public Edge(bool top, PdfCellBorderPriority priority, PdfCellBorderSide side, double left, double right, double y,
                Action<StringBuilder, double, double> paint) {
                Top = top; Priority = priority; Side = side; Left = left; Right = right; Y = y; Paint = paint;
            }
            public bool Top { get; }
            public PdfCellBorderPriority Priority { get; }
            public PdfCellBorderSide Side { get; }
            public double Left { get; }
            public double Right { get; }
            public double Y { get; }
            public Action<StringBuilder, double, double> Paint { get; }
            public List<(double Left, double Right)> Hidden { get; } = new();
        }

        private readonly List<Edge> edges = new();
        private readonly List<Action<StringBuilder, PdfCellBorderSide, double>> closing = new();
        private double closingY = double.PositiveInfinity;

        public CollapsedTableBorders(PdfTableBreakBorders? breaks) => Breaks = breaks;

        /// <summary>The lines that close the table where a page ends, or null where the lines between the rows do.</summary>
        public PdfTableBreakBorders? Breaks { get; }

        /// <summary>Whether the rule being painted is the first or last one of the table on this page, which closes the frame there.</summary>
        public bool PaintsFrameEdge { get; private set; }

        public void Add(bool top, PdfCellBorderPriority priority, bool enabled, PdfCellBorderSide? side,
            double left, double right, double y, Action<StringBuilder, double, double> paint,
            ISet<int>? hidden = null, double[]? widths = null) {
            if (right <= left || !enabled || !IsRenderableCellBorderSide(side)) return;
            if (hidden == null || hidden.Count == 0 || widths == null) {
                edges.Add(new Edge(top, priority, side!, left, right, y, paint));
                return;
            }
            double position = left;
            for (int index = 0; index < widths.Length && position < right; index++) {
                double end = index == widths.Length - 1 ? right : Math.Min(right, position + widths[index]);
                if (!hidden.Contains(index) && end > position) edges.Add(new Edge(top, priority, side!, position, end, y, paint));
                position = end;
            }
        }

        /// <summary>Records the lower side of a cell, which the table's own line takes when the page ends below it. A side of the cell's own has no paint here.</summary>
        public void AddClosing(double y, Action<StringBuilder, PdfCellBorderSide, double>? paint) {
            if (y < closingY - .001D) {
                closing.Clear();
                closingY = y;
            }
            if (paint != null && y < closingY + .001D) closing.Add(paint);
        }

        /// <summary>Paints the rules of a page, which ends below <paramref name="closingRow"/> when the table goes on.</summary>
        public void Flush(StringBuilder output, int? closingRow = null) {
            if (Breaks != null && closingRow is { } last && closing.Count > 0) {
                edges.RemoveAll(edge => !edge.Top && edge.Priority == PdfCellBorderPriority.Table && Math.Abs(edge.Y - closingY) < .001D);
                if (Breaks.Bottoms[last] is { } side && IsRenderableCellBorderSide(side)) {
                    PaintsFrameEdge = true;
                    double y = closingY + Breaks.RulesAbove[last] - side.PaintThickness + side.Width.ToPoints() / 2D;
                    foreach (var paint in closing) paint(output, side, y);
                }
            }
            closing.Clear();
            closingY = double.PositiveInfinity;
            if (edges.Count == 0) return;
            var ordered = edges.OrderBy(edge => edge.Y).ToArray();
            double lowest = ordered[0].Y + .001D, highest = ordered[ordered.Length - 1].Y - .001D;
            for (int start = 0; start < ordered.Length;) {
                int end = start + 1;
                while (end < ordered.Length && ordered[end].Y - ordered[start].Y < .001D) end++;
                var top = ordered.Skip(start).Take(end - start).Where(edge => edge.Top).OrderBy(edge => edge.Left).ToArray();
                var bottom = ordered.Skip(start).Take(end - start).Where(edge => !edge.Top).OrderBy(edge => edge.Left).ToArray();
                int i = 0, j = 0;
                while (i < top.Length && j < bottom.Length) {
                    Edge first = top[i], second = bottom[j];
                    double left = Math.Max(first.Left, second.Left), right = Math.Min(first.Right, second.Right);
                    if (right > left) {
                        if (Suppresses(first, second)) second.Hidden.Add((left, right));
                        if (Suppresses(second, first)) first.Hidden.Add((left, right));
                    }
                    if (first.Right <= second.Right) i++;
                    if (second.Right <= first.Right) j++;
                }
                start = end;
            }
            foreach (Edge edge in edges) {
                PaintsFrameEdge = edge.Y <= lowest || edge.Y >= highest;
                double left = edge.Left;
                foreach (var hidden in edge.Hidden.OrderBy(range => range.Left)) {
                    if (hidden.Left > left) edge.Paint(output, left, hidden.Left);
                    left = Math.Max(left, hidden.Right);
                }
                if (left < edge.Right) edge.Paint(output, left, edge.Right);
            }
            edges.Clear();
        }

        private static bool Suppresses(Edge winner, Edge other) =>
            winner.Priority == other.Priority ? winner.Side.Outranks(other.Side) : winner.Priority == PdfCellBorderPriority.Cell;
    }
}
