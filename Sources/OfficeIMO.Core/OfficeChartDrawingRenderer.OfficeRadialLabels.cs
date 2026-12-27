namespace OfficeIMO.Drawing;

// Labels of the slices of charts read from an Office file, placed as measured in PowerPoint's output.
public static partial class OfficeChartDrawingRenderer {
    // Office draws an automatic pie this much smaller when labels may stand beside it, whatever they contain.
    private const double OfficeRadialLabelScale = 0.865D;

    // A label at the inside or outside end keeps this distance from the circle.
    private const double OfficeSliceLabelDistance = 5D;

    // A leader line ends this far from the text and runs level for the last piece.
    private const double OfficeLeaderTextGap = 1.5D;
    private const double OfficeLeaderLevelLength = 4.5D;

    // A best-fit label that makes room for its neighbours by turning this far gets a leader line, and room for it.
    private const double OfficeLeaderTurn = Math.PI / 60D;
    private const double OfficeLeaderRoom = 8D;

    /// <summary>The label of a slice, or of a segment of the bar beside a pie.</summary>
    private sealed class OfficeSliceLabel {
        internal OfficeSliceLabel(OfficeLabel label, double centerX, double centerY, double outer, double inner, double start, double sweep) {
            Label = label; CenterX = centerX; CenterY = centerY; Outer = outer; Inner = inner; Middle = Angle = start + sweep / 2D;
        }

        internal OfficeLabel Label { get; }
        internal double CenterX { get; }
        internal double CenterY { get; }
        internal double Outer { get; }
        internal double Inner { get; }
        internal PieTilt Tilt { get; init; } = PieTilt.None;

        /// <summary>The middle of the slice, and where the label stands after making room for others.</summary>
        internal double Middle { get; }
        internal double Angle { get; set; }

        /// <summary>Whether the label stands beside its slice because it does not fit inside.</summary>
        internal bool Displaceable { get; set; }
        internal bool Displaced => Math.Abs(Angle - Middle) > OfficeLeaderTurn;
        internal double Left { get; set; }
        internal double Top { get; set; }

        /// <summary>Where a leader line starts: on the circle, or in the middle of a ring.</summary>
        internal OfficePoint Anchor {
            get {
                double radius = Inner > 0D ? (Inner + Outer) / 2D : Outer;
                return new OfficePoint(CenterX + Math.Cos(Middle) * radius, CenterY + Math.Sin(Middle) * radius * Tilt.Flatten);
            }
        }
    }

    /// <summary>Whether an automatic pie makes room for labels, which it does for every label not stored inside its slice.</summary>
    private static bool HasOfficeLabelsBesideSlices(OfficeChartLayout layout, int seriesIndex, int pointCount) {
        for (int point = 0; point < pointCount; point++)
            if (HasOfficeLabel(layout, seriesIndex, point) &&
                (GetLabelSettings(layout, seriesIndex, point)?.Position ?? layout.DataLabelPosition) is not OfficeChartDataLabelPosition.Center and not OfficeChartDataLabelPosition.InsideEnd)
                return true;
        return false;
    }

    /// <summary>Adds the label of a slice to those that are placed together once all slices are drawn. An inner radius above zero stands for a ring.</summary>
    private static void QueueOfficeSliceLabel(List<OfficeSliceLabel> labels, OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout,
        OfficeChartStyle style, OfficeSeries series, int seriesIndex, int pointIndex, string category, double ratio, double centerX, double centerY,
        double outer, double inner, double start, double sweep, double? value = null, PieTilt? tilt = null) {
        PieTilt seen = tilt ?? PieTilt.None;
        OfficeColor color = GetPointColor(style, series, pointIndex);
        OfficeLabel? Create(double? textWidth) => CreateOfficeLabel(drawing, snapshot, layout, style, series, seriesIndex, pointIndex, category, color,
            OfficeChartType.Pie, ratio, textWidth, value);
        if (Create(null) is not { } label) return;
        OfficeChartDataLabelPosition position = label.Layout.DataLabelPosition;
        // A moved label counts its distance from the outside of its slice.
        if (label.Moved && position is not OfficeChartDataLabelPosition.Center and not OfficeChartDataLabelPosition.InsideEnd) position = OfficeChartDataLabelPosition.OutsideEnd;
        double middle = start + sweep / 2D, x = Math.Cos(middle), y = Math.Sin(middle);
        double distance = (inner + outer) / 2D;
        bool besides = false;
        if (inner <= 0D && position == OfficeChartDataLabelPosition.InsideEnd) {
            // A label that is larger than its slice stays in the middle instead of moving to the slice on the other side.
            distance = Math.Max(0D, outer - OfficeSliceLabelDistance - Math.Min(label.Width / 2D / Math.Max(1E-9D, Math.Abs(x)), label.Height / 2D / Math.Abs(seen.Flatten) / Math.Max(1E-9D, Math.Abs(y))));
        } else if (inner <= 0D && position != OfficeChartDataLabelPosition.Center) {
            besides = true;
            if (position != OfficeChartDataLabelPosition.OutsideEnd) {
                // Best fit is inside the slice, against the circle, in lines as narrow as that takes.
                double step = Math.Max(4D, label.Layout.DataLabelFontSize.ToPoints());
                OfficeLabel? narrower = label;
                for (int attempt = 0; attempt < 12 && narrower != null; attempt++) {
                    if (TryFitInsideSlice(narrower, outer, start, sweep, seen.Flatten, out distance)) {
                        label = narrower;
                        besides = false;
                        break;
                    }
                    if (label.Settings?.Width != null || narrower.BreaksWords) break;
                    narrower = Create(narrower.Width - narrower.KeyRoom - 2D * OfficeLabelSideInset - step);
                    if (narrower?.BreaksWords == true) break;
                }
            }
        }
        var queued = new OfficeSliceLabel(label, centerX, centerY, outer, inner, start, sweep) {
            Tilt = seen,
            Displaceable = besides && position != OfficeChartDataLabelPosition.OutsideEnd && !label.Moved,
            Left = centerX + x * distance - label.Width / 2D,
            Top = centerY + y * distance * seen.Flatten - label.Height / 2D
        };
        if (besides) PlaceOfficeLabelBesideSlice(drawing, queued, position == OfficeChartDataLabelPosition.OutsideEnd ? OfficeSliceLabelDistance : 0D);
        labels.Add(queued);
    }

    // The label is pushed out along the middle of the slice until one of its lines touches the circle.
    private static bool TryFitInsideSlice(OfficeLabel label, double radius, double start, double sweep, double flatten, out double distance) {
        double x = Math.Cos(start + sweep / 2D), y = Math.Sin(start + sweep / 2D);
        distance = double.MaxValue;
        if (!(sweep > 0D)) return false;
        IReadOnlyList<(double Left, double Top, double Right, double Bottom)> lines = GetOfficeLineBounds(label)
            .Select(line => (line.Left, Math.Min(line.Top / flatten, line.Bottom / flatten), line.Right, Math.Max(line.Top / flatten, line.Bottom / flatten))).ToArray();
        foreach ((double left, double top, double right, double bottom) in lines)
            foreach ((double cornerX, double cornerY) in new[] { (left, top), (right, top), (left, bottom), (right, bottom) }) {
                double along = x * cornerX + y * cornerY, room = along * along - cornerX * cornerX - cornerY * cornerY + radius * radius;
                if (room < 0D) return false;
                distance = Math.Min(distance, Math.Sqrt(room) - along);
            }
        if (distance < 0D) return false;
        // A slice that is the whole pie has no edges to cross.
        if (sweep >= Math.PI * 2D - 1E-9D) return true;
        foreach ((double left, double top, double right, double bottom) in lines) {
            double lineLeft = left + x * distance, lineRight = right + x * distance, lineTop = top + y * distance, lineBottom = bottom + y * distance;
            if (lineLeft < 0D && lineRight > 0D && lineTop < 0D && lineBottom > 0D) return false;
            foreach ((double cornerX, double cornerY) in new[] { (lineLeft, lineTop), (lineRight, lineTop), (lineLeft, lineBottom), (lineRight, lineBottom) }) {
                double offset = Math.Atan2(cornerY, cornerX) - start;
                offset -= Math.Floor(offset / (Math.PI * 2D)) * Math.PI * 2D;
                if (offset > sweep) return false;
            }
        }
        return true;
    }

    // The room each line needs around the middle of the label; a label with a visible box needs all of the box.
    private static IReadOnlyList<(double Left, double Top, double Right, double Bottom)> GetOfficeLineBounds(OfficeLabel label) {
        double halfWidth = label.Width / 2D, halfHeight = label.Height / 2D;
        if (label.KeyRoom > 0D || label.Lines.Count < 2 || HasVisibleDataLabelBox(label.Style)) return new[] { (-halfWidth, -halfHeight, halfWidth, halfHeight) };
        var bounds = new (double, double, double, double)[label.Lines.Count];
        double top = -label.Lines.Count * label.LineHeight / 2D;
        for (int line = 0; line < bounds.Length; line++, top += label.LineHeight) {
            double half = GetOfficeLineWidth(label.Lines[line]) / 2D + OfficeLabelSideInset;
            bounds[line] = (-half, top, half, top + label.LineHeight);
        }
        return bounds;
    }

    // The label touches a point beside the circle with the side or corner that faces the slice.
    private static void PlaceOfficeLabelBesideSlice(OfficeDrawing drawing, OfficeSliceLabel item, double gap) {
        double x = Math.Cos(item.Angle), y = Math.Sin(item.Angle), radius = item.Outer + gap;
        double across = Math.Abs(y) < 1E-9D ? 1D : Math.Min(1D, Math.Abs(x / y) * 3.08D);
        double along = Math.Abs(x) < 1E-9D ? 1D : Math.Min(1D, Math.Abs(y / x));
        double left = item.CenterX + x * radius + Math.Sign(x) * item.Label.Width / 2D * across - item.Label.Width / 2D;
        // The label keeps clear of the rim of a pie with a height.
        double top = item.CenterY + y * radius * item.Tilt.Flatten + (Math.Max(0D, y) * item.Tilt.Rim + Math.Sign(y) * item.Label.Height / 2D * along) * Math.Sign(item.Tilt.Flatten) - item.Label.Height / 2D;
        item.Left = FitDataLabelX(drawing, left, item.Label.Width);
        item.Top = FitDataLabelY(drawing, top, item.Label.Height);
    }

    /// <summary>Makes room between the best-fit labels beside a pie, and draws all labels of the pie.</summary>
    private static void DrawOfficeSliceLabels(OfficeDrawing drawing, List<OfficeSliceLabel> labels) {
        // The labels of a second pie have neighbours of their own.
        foreach (IGrouping<double, OfficeSliceLabel> pie in labels.Where(item => item.Displaceable).GroupBy(item => item.CenterX))
            SeparateOfficeSliceLabels(drawing, pie.ToList());
        foreach (OfficeSliceLabel item in labels) {
            double left = item.Left, top = item.Top;
            MoveOfficeLabel(drawing, item.Label, ref left, ref top);
            if ((item.Label.Moved || item.Displaceable && item.Displaced) && item.Label.Layout.ShowDataLabelLeaderLines)
                AddSliceLeaderLine(drawing, item, left, top);
            DrawOfficeLabel(drawing, item.Label, left, top);
        }
    }

    private static void SeparateOfficeSliceLabels(OfficeDrawing drawing, List<OfficeSliceLabel> beside) {
        const double turn = Math.PI / 180D;
        bool crowded = beside.Count > 1;
        for (int pass = 0; crowded && pass < 180; pass++) {
            crowded = false;
            for (int index = 0; index < beside.Count; index++) {
                OfficeSliceLabel first = beside[index], second = beside[(index + 1) % beside.Count];
                // The last label is no neighbour of the first one across a large slice. Pushing that pair too would undo the turns of the others.
                // The labels are in the order of the slices, so also those of slices without a size have a first and a last one.
                double between = second.Middle - first.Middle + (index == beside.Count - 1 ? Math.PI * 2D : 0D);
                if (between > Math.PI || !Overlap(first, second)) continue;
                crowded = true;
                first.Angle -= turn;
                second.Angle += turn;
                PlaceOfficeLabelBesideSlice(drawing, first, first.Displaced ? OfficeLeaderRoom : 0D);
                PlaceOfficeLabelBesideSlice(drawing, second, second.Displaced ? OfficeLeaderRoom : 0D);
            }
        }

        // Only the texts keep apart, not the room around them.
        static bool Overlap(OfficeSliceLabel first, OfficeSliceLabel second) =>
            Math.Min(first.Left + first.Label.Width, second.Left + second.Label.Width) - Math.Max(first.Left, second.Left) > 2D * OfficeLabelSideInset &&
            Math.Min(first.Top + first.Label.Height, second.Top + second.Label.Height) - Math.Max(first.Top, second.Top) > 2D * OfficeLabelTopInset;
    }

    private static void AddSliceLeaderLine(OfficeDrawing drawing, OfficeSliceLabel item, double left, double top) {
        OfficeLabel label = item.Label;
        // No line leads to a label on the pie, or through it.
        double nearX = Math.Max(left, Math.Min(item.CenterX, left + label.Width)) - item.CenterX;
        double nearY = (Math.Max(top, Math.Min(item.CenterY, top + label.Height)) - item.CenterY) / item.Tilt.Flatten;
        if (nearX * nearX + nearY * nearY < item.Outer * item.Outer) return;
        AddBentLeaderLine(drawing, label, item.Anchor, left, top, (item.CenterX, item.CenterY, Math.Cos(item.Middle), Math.Sin(item.Middle), item.Outer, item.Tilt.Flatten),
            lastLine: !label.Moved);
    }

    // The line turns level before it reaches the side of the text that faces its start.
    private static void AddBentLeaderLine(OfficeDrawing drawing, OfficeLabel label, OfficePoint start, double left, double top,
        (double CenterX, double CenterY, double X, double Y, double Radius, double Flatten)? circle, bool lastLine = false) {
        bool toLeftSide = left + label.Width / 2D > start.X, boxed = HasVisibleDataLabelBox(label.Style);
        double inset = boxed ? 0D : OfficeLabelSideInset - OfficeLeaderTextGap;
        double endX = toLeftSide ? left + (boxed ? label.KeyRoom : 0D) + inset : left + label.Width - inset;
        double line = Math.Min(label.Height / 2D, OfficeLabelTopInset + 0.8D * label.LineHeight);
        double endY = top + (boxed ? label.Height / 2D : lastLine ? label.Height - line : line);
        double elbowX = endX + (toLeftSide ? -OfficeLeaderLevelLength : OfficeLeaderLevelLength);
        if (circle is { } pie && (elbowX - pie.CenterX) * pie.X + (endY - pie.CenterY) / pie.Flatten * pie.Y < pie.Radius) return;
        AddLeaderLine(drawing, label, start, new OfficePoint(elbowX, endY), new OfficePoint(endX, endY));
    }

    /// <summary>Draws the label of a segment of the bar beside a pie: to its right unless a place inside is stored.</summary>
    private static void AddOfficeSegmentLabel(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartStyle style,
        OfficeSeries series, int pointIndex, string category, double ratio, double left, double top, double width, double height) {
        if (CreateOfficeLabel(drawing, snapshot, layout, style, series, 0, pointIndex, category, GetPointColor(style, series, pointIndex),
                OfficeChartType.Pie, ratio) is not { } label) return;
        bool inside = label.Layout.DataLabelPosition is OfficeChartDataLabelPosition.Center or OfficeChartDataLabelPosition.InsideEnd;
        double labelLeft = inside ? left + (width - label.Width) / 2D : left + width + OfficeLabelDistance;
        double labelTop = label.Layout.DataLabelPosition == OfficeChartDataLabelPosition.InsideEnd ? top + OfficeLabelDistance : top + (height - label.Height) / 2D;
        MoveOfficeLabel(drawing, label, ref labelLeft, ref labelTop);
        bool overlaps = labelLeft < left + width && labelLeft + label.Width > left && labelTop < top + height && labelTop + label.Height > top;
        if (label.Moved && !overlaps && label.Layout.ShowDataLabelLeaderLines)
            AddBentLeaderLine(drawing, label, new OfficePoint(left + width, top + height / 2D), labelLeft, labelTop, circle: null);
        DrawOfficeLabel(drawing, label, labelLeft, labelTop);
    }
}
