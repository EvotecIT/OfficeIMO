namespace OfficeIMO.Drawing;

/// <summary>Draws the unit of a value axis read from a file, such as "Thousands", where Office puts it: outside the labels at the high end of the axis.</summary>
public static partial class OfficeChartDrawingRenderer {
    // The space between a unit and the labels, and between a unit and what stands outside it.
    private const double UnitLabelGap = 3D;
    // How far a unit starts inside the end of the plot, along a vertical and along a horizontal axis.
    private const double VerticalUnitInset = 3.7D;
    private const double HorizontalUnitInset = 3D;
    private const double UnitLineHeight = 1.23D;
    private const int MaximumUnitCharacters = 255;

    /// <summary>The unit of one axis, broken into lines. Its size is that on the page, after it is turned.</summary>
    private sealed class UnitBlock {
        internal UnitBlock(OfficeChartUnitLabel label, IReadOnlyList<string> lines, double length, int degrees) {
            Label = label; Lines = lines; Length = length; Degrees = degrees;
        }

        internal OfficeChartUnitLabel Label { get; }
        internal IReadOnlyList<string> Lines { get; }
        internal double Length { get; }
        internal int Degrees { get; }
        internal double LineHeight => UnitLineHeight * Label.FontSize;
        internal double Width => Degrees == 0 ? Length : Lines.Count * LineHeight;
        internal double Height => Degrees == 0 ? Lines.Count * LineHeight : Length;
    }

    private static UnitBlock? CreateUnitBlock(OfficeChartUnitLabel? label, bool verticalAxis, double width, double height) {
        if (label == null) return null;
        string text = label.Text;
        if (text.Length > MaximumUnitCharacters) {
            ReportRenderApproximation("AxisUnit", "The end of a very long axis unit is left out.");
            text = text.Substring(0, char.IsHighSurrogate(text[MaximumUnitCharacters - 1]) ? MaximumUnitCharacters - 1 : MaximumUnitCharacters) + "…";
        }
        int degrees = label.Degrees ?? (verticalAxis ? -90 : 0);
        string family = string.IsNullOrWhiteSpace(label.FontFamily) ? OfficeFontInfo.Default.FamilyName : label.FontFamily!;
        // A long unit breaks where it would become longer than a plot usually is.
        double room = degrees != 0 ? 0.6D * height : (verticalAxis ? 0.3D : 0.6D) * width;
        string[] lines = WrapChartTitle(text, family, label.FontSize, label.FontStyle, room);
        return new UnitBlock(label, lines, lines.Max(line => MeasureChartTextWidth(line, family, label.FontSize, label.FontStyle)) + 2D, degrees);
    }

    // Draws a unit in the given corner, or as close to it as the picture allows.
    private static void AddUnitBlock(OfficeDrawing drawing, UnitBlock block, double left, double top, OfficeChartStyle style) {
        double band = block.LineHeight;
        if (block.Width > drawing.Width || block.Height > drawing.Height || block.Length > drawing.Width || band > drawing.Height) {
            ReportRenderApproximation("AxisUnit", "The unit of an axis is left out because the chart is too small for it.");
            return;
        }
        left = Math.Max(0D, Math.Min(left, drawing.Width - block.Width));
        top = Math.Max(0D, Math.Min(top, drawing.Height - block.Height));
        // The drawn font can be wider than the measured one, so the text gets the free room on both sides.
        double before = block.Degrees == 0 ? left : top, after = block.Degrees == 0 ? drawing.Width - left - block.Length : drawing.Height - top - block.Length;
        double spare = Math.Max(0D, Math.Min(0.1D * block.Length, Math.Min(before, Math.Min(after, (drawing.Width - block.Length) / 2D))));
        double length = block.Length + 2D * spare;
        if (block.Degrees == 0) left -= spare; else top -= spare;
        for (int index = 0; index < block.Lines.Count; index++) {
            if (string.IsNullOrWhiteSpace(block.Lines[index])) continue;
            if (block.Degrees == 0) {
                AddChartText(drawing, block.Lines[index], left, top + index * band, length, band, block.Label.FontSize, block.Label.Color,
                    OfficeAlignment.Center, style, block.Label.FontFamily, block.Label.FontStyle);
                continue;
            }
            // Text turned to the right starts its lines on the right.
            double bandLeft = left + (block.Degrees < 0 ? index : block.Lines.Count - 1 - index) * band;
            // The box before it is turned also stays inside the picture; the point it is turned around brings it into its band.
            double boxLeft = Math.Min(bandLeft, drawing.Width - length), boxTop = Math.Min(top, drawing.Height - band);
            double centerX = block.Degrees < 0 ? (bandLeft + boxLeft + length + top - boxTop) / 2D : (bandLeft + boxLeft + band + boxTop - top) / 2D;
            double centerY = block.Degrees < 0 ? top + boxLeft + length - centerX : top - boxLeft + centerX;
            AddLabelText(drawing, block.Lines[index], boxLeft, boxTop, length, band,
                new OfficeFontInfo(string.IsNullOrWhiteSpace(block.Label.FontFamily) ? style.FontFamily : block.Label.FontFamily!, block.Label.FontSize, block.Label.FontStyle),
                block.Label.Color, OfficeAlignment.Center, band,
                rotationDegrees: block.Degrees, rotationCenterX: centerX, rotationCenterY: centerY);
        }
    }

    /// <summary>The units beside the axes of one chart, the room they take there, and where they go.</summary>
    private readonly struct UnitBands {
        private readonly UnitBlock? _vertical, _horizontal, _secondary;
        private readonly bool _barChart, _verticalHigh, _horizontalHigh, _secondaryLow;
        private readonly double _verticalLabels, _secondaryLabels;

        internal UnitBands(OfficeChartLayout layout, bool barChart, double width, double height, bool verticalHigh, bool horizontalHigh, bool secondaryLow,
            double verticalLabels, double secondaryLabels, bool hasSecondaryAxis) {
            _barChart = barChart; _verticalHigh = verticalHigh; _horizontalHigh = horizontalHigh; _secondaryLow = secondaryLow;
            _verticalLabels = verticalLabels; _secondaryLabels = secondaryLabels;
            _vertical = !barChart && layout.ShowValueAxis ? CreateUnitBlock(layout.VerticalUnit, true, width, height) : null;
            // The horizontal axis of a scatter chart is the category axis of its layout.
            _horizontal = (barChart ? layout.ShowValueAxis : layout.ShowCategoryAxis) ? CreateUnitBlock(layout.HorizontalUnit, false, width, height) : null;
            _secondary = hasSecondaryAxis && layout.SecondaryValueAxis is { Look: { Deleted: false } } axis ? CreateUnitBlock(axis.Unit, !barChart, width, height) : null;
        }

        private static double Row(UnitBlock? block) => block == null ? 0D : block.Height + UnitLabelGap;

        // What a unit needs beyond the band that the labels of its axis have, which is often wider than they are.
        private static double Beside(UnitBlock? block, double labels, double band) =>
            block == null ? 0D : Math.Max(0D, labels + 2D * UnitLabelGap + block.Width - band);

        /// <summary>The rows above and below the plot.</summary>
        internal double Above => Math.Max(_horizontalHigh ? Row(_horizontal) : 0D, _barChart && !_secondaryLow ? Row(_secondary) : 0D);
        internal double PrimaryBelow => _horizontalHigh ? 0D : Row(_horizontal);
        internal double Below => PrimaryBelow + (_barChart && _secondaryLow ? Row(_secondary) : 0D);

        /// <summary>The columns on the left, first that of the primary axis, and on the right.</summary>
        internal double PrimaryLeft(double labelBand) => _verticalHigh ? 0D : Beside(_vertical, _verticalLabels, labelBand);
        internal double SecondaryLeft(double labelBand) => !_barChart && _secondaryLow ? Beside(_secondary, _secondaryLabels, labelBand) : 0D;
        internal double Right(double labelBand) => Math.Max(_verticalHigh ? Beside(_vertical, _verticalLabels, labelBand) : 0D,
            !_barChart && !_secondaryLow ? Beside(_secondary, _secondaryLabels, labelBand) : 0D);

        /// <summary>The column of the primary vertical axis in a chart with depth, whose labels take no more room than they need.</summary>
        internal double VerticalWidth => _vertical == null ? 0D : _vertical.Width + UnitLabelGap;

        /// <summary>Draws the units. The edges are those of the labels that face the plot.</summary>
        internal void Draw(OfficeDrawing drawing, OfficeChartStyle style, double plotTop, double plotRight,
            double verticalEdge, double secondaryEdge, double horizontalAbove, double horizontalBelow, double secondaryAbove, double secondaryBelow) {
            if (_vertical != null) Column(_vertical, _verticalHigh, verticalEdge, _verticalLabels);
            if (_horizontal != null) Line(_horizontal, _horizontalHigh, horizontalAbove, horizontalBelow);
            if (_secondary == null) return;
            if (_barChart) Line(_secondary, !_secondaryLow, secondaryAbove, secondaryBelow);
            else Column(_secondary, !_secondaryLow, secondaryEdge, _secondaryLabels);

            void Column(UnitBlock block, bool right, double edge, double labels) {
                double distance = labels > 0D ? labels + UnitLabelGap : 0D;
                AddUnitBlock(drawing, block, right ? edge + distance : edge - distance - block.Width, plotTop + VerticalUnitInset, style);
            }

            void Line(UnitBlock block, bool above, double top, double bottom) =>
                AddUnitBlock(drawing, block, plotRight - HorizontalUnitInset - block.Width, above ? top - 1D - block.Height : bottom, style);
        }
    }

    // Office leaves this much between the unit of a radar chart, which stands beside the top of the web, and the web.
    private const double RadarUnitDistance = 29D;

    private static void AddRadarUnit(OfficeDrawing drawing, OfficeChartLayout layout, double centerX, double centerY, double radius, OfficeChartStyle style) {
        if (CreateUnitBlock(layout.VerticalUnit, false, drawing.Width / 2D, drawing.Height) is { } block)
            AddUnitBlock(drawing, block, centerX - radius - RadarUnitDistance - block.Width, centerY - radius + VerticalUnitInset, style);
    }

    // How wide the labels of a value axis are, without the room around them.
    private static double MeasureTickLabels(ValueRange range, IReadOnlyList<double> ticks, OfficeChartLayout layout, bool percentDefault) =>
        MeasureValueAxisLabelBandWidth(range, ticks, layout, percentDefault, horizontalValueAxis: false, minimumWidth: 0D) - AxisLabelHorizontalPadding;

    // Units with a format of their own are drawn by the blocks above, and not in the text of their axis.
    private static OfficeChartLayout WithoutPlainUnits(OfficeChartLayout layout) {
        if (layout.HorizontalUnit != null) layout = layout with { HorizontalAxisDisplayUnitLabel = null };
        if (layout.VerticalUnit != null) layout = layout with { VerticalAxisDisplayUnitLabel = null };
        return layout.SecondaryValueAxis is { Unit: not null } secondary
            ? layout with { SecondaryValueAxis = secondary.WithDisplayUnits(secondary.DisplayUnitDivisor, null) } : layout;
    }
}
