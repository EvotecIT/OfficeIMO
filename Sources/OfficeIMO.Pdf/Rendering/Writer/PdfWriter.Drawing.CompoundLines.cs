namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>One stroke of a line: its place among the strokes, its width and the distance of its centre from the outer side of the line.</summary>
    private readonly record struct LineStroke(int Index, int Count, double Width, double Center) {
        internal bool IsOuter => Index == 0;

        internal bool IsInner => Index == Count - 1;
    }

    // A frame painted on the page grid, or one of compound lines, is painted stroke by stroke, so its corners are complete.
    private static bool PaintsStrokes(PdfPanelBorder border, PaintGrid? grid) =>
        border.Strokes != null || grid != null && border.DashStyle == OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid;

    private static bool PaintsCorners(PdfCellBorderSide border, PaintGrid? grid) =>
        grid != null && border.DashPattern == null && border.DashStyle == OfficeIMO.Drawing.OfficeStrokeDashStyle.Solid;

    private static bool PaintsStrokes(PdfCellBorderSide border, PdfCellBorderSide? start, PdfCellBorderSide? end, PaintGrid? grid) =>
        border.Strokes != null || PaintsCorners(border, grid) &&
        (HasPair(true, border) || HasPair(true, start) || HasPair(true, end));

    /// <summary>The strokes of a line from its outer side to its inner one.</summary>
    private static LineStroke[] GetLineStrokes(double[] strokes, bool reversed) {
        var result = new LineStroke[(strokes.Length + 1) / 2];
        double position = 0D;
        for (int index = 0; index < strokes.Length; index++) {
            double width = strokes[reversed ? strokes.Length - 1 - index : index];
            if (index % 2 == 0) result[index / 2] = new LineStroke(index / 2, result.Length, width, position + width / 2D);
            position += width;
        }
        return result;
    }

    /// <summary>
    /// How far from the outer side of a crossing line a stroke ends. Outer strokes meet at the outer corner and inner ones at
    /// the inner corner; a stroke between them ends at its counterpart, or in the middle of a line with other strokes.
    /// </summary>
    private static double GetStrokeEnd(LineStroke stroke, double[] crossing, bool reversed, bool horizontal) {
        LineStroke[] others = GetLineStrokes(crossing, reversed);
        LineStroke other = stroke.IsOuter ? others[0] : stroke.IsInner ? others[others.Length - 1]
            : others.Length == stroke.Count ? others[stroke.Index] : new LineStroke(0, 1, 0D, crossing.Sum() / 2D);
        // The corner itself belongs to the horizontal line.
        return horizontal ? other.Center - other.Width / 2D : other.Center;
    }

    private static void DrawPanelStrokes(StringBuilder sb, PdfPanelBorder border, bool horizontal, double position, double outward,
        double from, double to, PdfPanelBorder? start, PdfPanelBorder? end, bool artifact, PaintGrid? grid) {
        double[] strokes = border.GetStrokes();
        double outer = position + outward * strokes.Sum() / 2D;
        // The strokes are listed from the top down or from the left, which is outside for a top or left border.
        bool reversed = horizontal ? outward < 0D : outward > 0D;
        foreach (LineStroke stroke in GetLineStrokes(strokes, reversed)) {
            DrawStroke(sb, border.Color!.Value, border.DashStyle, stroke, horizontal, outer - outward * stroke.Center,
                from - Reach(start, startsLine: true), to + Reach(end, startsLine: false), artifact, grid);

            double Reach(PdfPanelBorder? side, bool startsLine) {
                if (!IsRenderablePanelBorderSide(side)) return 0D;
                double[] crossing = side!.GetStrokes();
                // Upwards a line starts at the bottom, whose strokes are listed from the inside.
                return crossing.Sum() / 2D - GetStrokeEnd(stroke, crossing, reversed: horizontal ? !startsLine : startsLine, horizontal);
            }
        }
    }

    private static void DrawCellStrokes(StringBuilder sb, PdfCellBorderSide border, bool horizontal, double position, double inward,
        double from, double to, PdfCellBorderSide? start, PdfCellBorderSide? end, bool artifact, PaintGrid? grid, bool interior) {
        double outer = position - inward * (GetCellBorderPairOutset(border) + border.Width.ToPoints() / 2D);
        bool reversed = horizontal ? inward > 0D : inward < 0D;
        LineStroke[] strokes = GetLineStrokes(border.GetStrokes(), reversed);
        if (border.StrokeColors != null) {
            // Strokes of their own color touch each other. The middle one goes under the others, so that rounding leaves no gap.
            strokes = strokes.Select(stroke => stroke.IsOuter || stroke.IsInner ? stroke
                : stroke with { Width = stroke.Width + strokes[stroke.Index - 1].Width / 2D + strokes[stroke.Index + 1].Width / 2D })
                .OrderBy(stroke => stroke.IsOuter || stroke.IsInner).ToArray();
        }
        foreach (LineStroke stroke in strokes) {
            OfficeColor color = border.StrokeColors?[reversed ? stroke.Count - 1 - stroke.Index : stroke.Index] ?? border.Color!.Value;
            DrawStroke(sb, color, border.DashStyle, stroke, horizontal, outer + inward * stroke.Center,
                from - Reach(start, startsLine: true), to + Reach(end, startsLine: false), artifact, grid);

            double Reach(PdfCellBorderSide? side, bool startsLine) {
                if (!IsRenderableCellBorderSide(side)) return 0D;
                // A line between cells ends at the nearest stroke of a compound line it meets, except that the middle strokes of two such lines cross.
                bool between = !stroke.IsOuter && !stroke.IsInner;
                LineStroke meeting = interior && !(between && side!.Interior) ? new LineStroke(1, 2, 0D, 0D) : stroke;
                return GetCellBorderPairOutset(side) + side!.Width.ToPoints() / 2D -
                    GetStrokeEnd(meeting, side.GetStrokes(), reversed: horizontal ? !startsLine : startsLine, horizontal);
            }
        }
    }

    private static void DrawStroke(StringBuilder sb, global::OfficeIMO.OfficeColor color, OfficeIMO.Drawing.OfficeStrokeDashStyle dashStyle,
        LineStroke stroke, bool horizontal, double position, double from, double to, bool artifact, PaintGrid? grid) {
        if (to <= from) return;
        if (horizontal) DrawStyledHLine(sb, color, stroke.Width, dashStyle, from, to, position, artifact, grid: grid);
        else DrawStyledVLine(sb, color, stroke.Width, dashStyle, position, to, from, artifact, grid: grid);
    }
}
