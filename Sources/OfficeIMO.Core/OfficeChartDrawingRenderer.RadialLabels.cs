namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // Both sides need the maximum supported label width, a leader gap, and frame padding.
    private const double OutsideRadialLabelGutters = 174D;
    private const double MaximumReservedRadialLabelWidth = 78D;

    private static bool HasOutsideRadialLabelGutters(double visualWidth) => visualWidth > OutsideRadialLabelGutters;

    private static double ReserveOutsideRadialLabelGutters(double radius, double visualWidth) {
        return Math.Min(radius, (visualWidth - OutsideRadialLabelGutters) / 2D);
    }

    // A placed pie keeps the size its plot area gives it, so the widest supported label must fit beside it.
    private static bool HasOutsideRadialLabelGutters(double centerX, double radius, double leftBound, double rightBound) =>
        centerX - radius - OutsideRadialLabelGutters / 2D >= leftBound && centerX + radius + OutsideRadialLabelGutters / 2D <= rightBound;

    /// <summary>Places a pie or doughnut, and moves its outside labels into the slices when the chart has no room beside them.</summary>
    private static void PlaceRadialSlices(OfficeChartSnapshot snapshot, OfficeChartLayout layout, double width, double height,
        double contentTop, double bottomLegendHeight, double legendWidth, ref bool outsideLabels,
        out double centerX, out double centerY, out double radius, out double visualWidth, out double contentHeight) {
        bool leftLegend = layout.LegendPosition == OfficeChartLegendPosition.Left;
        if (IsOfficeChart(layout)) {
            // Office draws a pie as large as the bubble plot of the same chart.
            if (contentTop > 0D) contentTop += OfficeTitleExtraHeight;
            if (bottomLegendHeight > 0D) bottomLegendHeight += OfficeLegendExtraHeight;
            GetRadialPlotGeometry(width, height, contentTop, bottomLegendHeight, legendWidth, leftLegend, OfficeBubblePlotMargin, OfficeBubblePlotMargin,
                out centerX, out centerY, out radius, out visualWidth, out contentHeight);
            PlaceRadialPlotArea(layout, width, height, 0D, 0D, ref centerX, ref centerY, ref radius);
            return;
        }
        while (true) {
            GetRadialPlotGeometry(width, height, contentTop, bottomLegendHeight, legendWidth,
                leftLegend, outsideLabels ? 180D : 48D, outsideLabels ? 56D : 36D,
                out centerX, out centerY, out radius, out visualWidth, out contentHeight);
            bool placed = PlaceRadialPlotArea(layout, width, height, 0D, 0D, ref centerX, ref centerY, ref radius);
            if (!outsideLabels) return;
            if (placed ? HasOutsideRadialLabelGutters(centerX, radius, leftLegend ? legendWidth : 0D, leftLegend ? width : width - legendWidth)
                : HasOutsideRadialLabelGutters(visualWidth)) {
                if (!placed) radius = ReserveOutsideRadialLabelGutters(radius, visualWidth);
                return;
            }
            outsideLabels = false;
            ReportRenderApproximation(snapshot.Name, "Data labels outside the slices are drawn inside them because the chart has no room beside them.");
        }
    }

    private sealed class RadialOutsideLabel {
        internal RadialOutsideLabel(string text, double width, double height, double anchorX,
            double anchorY, bool rightSide, bool hasSlice) {
            Text = text;
            Width = width;
            Height = height;
            AnchorX = anchorX;
            AnchorY = anchorY;
            RightSide = rightSide;
            HasSlice = hasSlice;
        }

        internal string Text { get; }
        internal double Width { get; }
        internal double Height { get; }
        internal double AnchorX { get; }
        internal double AnchorY { get; }
        internal bool RightSide { get; }
        internal bool HasSlice { get; }
        internal double X { get; set; }
        internal double Y { get; set; }
    }

    private static void QueueRadialOutsideLabel(List<RadialOutsideLabel> labels,
        OfficeChartLayout layout, OfficeChartStyle style, string category, OfficeSeries series, double value,
        double total, double centerX, double centerY, double outerRadius, double angle,
        bool hasSlice, double percentageRatio, int pointIndex) {
        string text = FormatDataLabel(layout, category, series, value, total, percentageRatio, pointIndex);
        if (string.IsNullOrWhiteSpace(text)) return;
        var font = new OfficeFontInfo(string.IsNullOrWhiteSpace(layout.DataLabelFontFamily)
            ? style.FontFamily : layout.DataLabelFontFamily!, layout.DataLabelFontSize.ToPoints(),
            layout.DataLabelFontStyle ?? OfficeFontStyle.Regular);
        OfficeTextMeasurer measurer = OfficeTextMeasurer.Create(font);
        double measuredWidth = measurer.MeasureWidth(text, measurer.CreateStyle(font)) *
            OfficeTextMeasurer.PointsPerInch / OfficeTextMeasurer.DefaultDpi;
        double labelWidth = Math.Max(40D, measuredWidth + 12D);
        double labelHeight = Math.Max(12D, layout.DataLabelFontSize.ToPoints() + 6D);
        labels.Add(new RadialOutsideLabel(text, labelWidth, labelHeight,
            centerX + Math.Cos(angle) * outerRadius,
            centerY + Math.Sin(angle) * outerRadius,
            Math.Cos(angle) >= 0D, hasSlice));
    }

    private static void AddRadialOutsideLabels(OfficeDrawing drawing,
        IReadOnlyList<RadialOutsideLabel> labels, OfficeChartLayout layout, OfficeChartStyle style, string source,
        double leftBound, double rightBound, double topBound, double bottomBound,
        double centerX, double edgeRadius) {
        if (labels.Count == 0) return;
        var drawn = new List<RadialOutsideLabel>();
        topBound = Math.Max(0D, topBound);
        bottomBound = Math.Min(drawing.Height, bottomBound);
        bool complete = true;
        foreach (bool rightSide in new[] { false, true }) {
            // Every side holds labels of the reserved width; longer ones need the room that the chart really has.
            double room = Math.Max(MaximumReservedRadialLabelWidth,
                (rightSide ? rightBound - centerX : centerX - leftBound) - edgeRadius - 9D);
            RadialOutsideLabel[] side = labels.Where(label => label.RightSide == rightSide && label.Width <= room)
                .OrderBy(label => label.AnchorY).ToArray();
            complete &= side.Length == labels.Count(label => label.RightSide == rightSide);
            if (side.Length == 0) continue;
            const double gap = 2D;
            int fitting = 0;
            for (double used = 0D; fitting < side.Length; fitting++) {
                used += side[fitting].Height;
                if (used + gap * fitting > bottomBound - topBound) break;
            }
            if (fitting < side.Length) {
                complete = false;
                if (fitting == 0) continue;
                // Labels of slices stay before those of zero values.
                side = side.OrderByDescending(label => label.HasSlice).Take(fitting).OrderBy(label => label.AnchorY).ToArray();
            }
            drawn.AddRange(side);
            double cursor = topBound;
            foreach (RadialOutsideLabel label in side) {
                label.Y = Math.Max(label.AnchorY - label.Height / 2D, cursor);
                cursor = label.Y + label.Height + gap;
                double preferredX = rightSide
                    ? centerX + edgeRadius + 7D
                    : centerX - edgeRadius - 7D - label.Width;
                label.X = Math.Max(leftBound + 2D,
                    Math.Min(rightBound - label.Width - 2D, preferredX));
            }
            if (side[side.Length - 1].Y + side[side.Length - 1].Height > bottomBound) {
                side[side.Length - 1].Y = bottomBound - side[side.Length - 1].Height;
                for (int index = side.Length - 2; index >= 0; index--)
                    side[index].Y = Math.Min(side[index].Y,
                        side[index + 1].Y - side[index].Height - gap);
            }
            if (side[0].Y < topBound) {
                double shift = topBound - side[0].Y;
                foreach (RadialOutsideLabel label in side) label.Y += shift;
            }
        }
        if (!complete) ReportRenderApproximation(source, "Data labels that do not fit beside the slices are left out.");
        OfficeColor lineColor = style.MutedTextColor;
        OfficeColor canvasBackground = style.ShowBackground
            ? CompositeLabelFill(style.BackgroundColor, OfficeColor.White)
            : OfficeColor.White;
        OfficeColor textColor = GetReadableDataLabelColor(
            CompositeLabelFill(style.DataLabelFillColor ?? canvasBackground, canvasBackground));
        foreach (RadialOutsideLabel label in drawn) {
            if (!label.HasSlice || !layout.ShowDataLabelLeaderLines) continue;
            double targetX = label.RightSide ? label.X : label.X + label.Width;
            double targetY = label.Y + label.Height / 2D;
            double elbowX = label.RightSide
                ? Math.Max(label.AnchorX, Math.Min(targetX, centerX + edgeRadius + 5D))
                : Math.Min(label.AnchorX, Math.Max(targetX, centerX - edgeRadius - 5D));
            AddPointLine(drawing, new[] {
                new OfficePoint(label.AnchorX, label.AnchorY),
                new OfficePoint(elbowX, label.AnchorY),
                new OfficePoint(targetX, targetY)
            }, lineColor, 0.5D);
        }
        foreach (RadialOutsideLabel label in drawn)
            AddDataLabel(drawing, layout, style, label.Text, label.X, label.Y,
                label.Width, label.Height, OfficeAlignment.Center, textColor);
    }
}
