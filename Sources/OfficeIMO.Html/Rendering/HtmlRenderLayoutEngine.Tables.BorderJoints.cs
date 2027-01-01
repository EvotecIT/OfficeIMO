namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>
    /// Decides how the lines of a collapsed grid meet. The strongest line at a crossing covers it, weaker lines stop at its
    /// edge, and equal double lines run through each other.
    /// </summary>
    private readonly struct CollapsedBorderJoints {
        private readonly CollapsedBorderGrid _winners;
        private readonly int _rows, _columns;

        internal CollapsedBorderJoints(CollapsedBorderGrid winners, int rows, int columns) {
            _winners = winners;
            _rows = rows;
            _columns = columns;
        }

        /// <summary>How far one end of a line goes beyond the center of the crossing, or stops before it when negative.</summary>
        /// <param name="line">The line that ends at the crossing.</param>
        /// <param name="horizontal">The direction of the line.</param>
        /// <param name="row">The row boundary of the crossing.</param>
        /// <param name="column">The column boundary of the crossing.</param>
        /// <param name="starts">Whether the line starts, and does not end, at the crossing.</param>
        internal double Extension(HtmlRenderBorderSide line, bool horizontal, int row, int column, bool starts) {
            HtmlRenderBorderSide? opposite = horizontal ? Horizontal(row, starts ? column - 1 : column) : Vertical(starts ? row - 1 : row, column);
            HtmlRenderBorderSide? first = horizontal ? Vertical(row - 1, column) : Horizontal(row, column - 1);
            HtmlRenderBorderSide? second = horizontal ? Vertical(row, column) : Horizontal(row, column);
            double reach = Math.Max(first?.Width ?? 0D, second?.Width ?? 0D) / 2D;
            if (reach <= 0D) return 0D;
            bool opaque = line.Color.A == byte.MaxValue;
            if (line.Style == "solid" && opaque && IsSame(line, opposite) && IsSame(line, first) && IsSame(line, second)) {
                // Lines of one look only leave a notch where a corner has no line on the other side.
                return horizontal && opposite == null && (first == null || second == null) ? reach : 0D;
            }

            if (opaque && line.Style is "dashed" or "dotted" && IsSame(line, opposite) && IsSame(line, first) && IsSame(line, second)) {
                // Equal dashed lines each start and end with a whole dash in the crossing.
                return reach;
            }

            int across = Math.Max(Compare(first, line), Compare(second, line)), along = Compare(opposite, line);
            bool covers = across < 0 || across == 0 && (line.Style == "double" || horizontal == IsTwoTone(line.Style));
            if (!covers || along > 0) return -reach;
            // Only one of two lines may cover the crossing when its color or its gaps would show there twice.
            return along == 0 && starts && (!opaque || line.Style is "dashed" or "dotted") ? -reach : reach;
        }

        private static bool IsSame(HtmlRenderBorderSide line, HtmlRenderBorderSide? other) => other == null || line.Equals(other.Value);

        private static bool IsTwoTone(string style) => HtmlRenderBorderStrokes.IsThreeDimensional(style);

        private static int Compare(HtmlRenderBorderSide? left, HtmlRenderBorderSide right) {
            if (left is not { } line) return -1;
            int width = line.Width.CompareTo(right.Width);
            return width != 0 ? width : CollapsedBorderStyleRank(line.Style).CompareTo(CollapsedBorderStyleRank(right.Style));
        }

        private HtmlRenderBorderSide? Horizontal(int row, int column) =>
            column < 0 || column >= _columns ? null : Painted(new CollapsedBorderKey(true, row, column));

        private HtmlRenderBorderSide? Vertical(int row, int column) =>
            row < 0 || row >= _rows ? null : Painted(new CollapsedBorderKey(false, column, row));

        private HtmlRenderBorderSide? Painted(CollapsedBorderKey key) =>
            _winners.TryGetBorder(key, out HtmlRenderBorderSide border) && border.IsPainted ? border : null;
    }
}
