using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Lightweight chart snapshot that consumers can render without depending on Excel or Open XML chart internals.
    /// </summary>
    internal sealed class ExcelChartInfo {
        internal ExcelChartInfo(
            string name,
            string? title,
            OfficeChartType chartType,
            ExcelChartData data,
            int rowIndex,
            int columnIndex,
            OfficeLength offsetX,
            OfficeLength offsetY,
            OfficeLength width,
            OfficeLength height,
            OfficeChartStyle? style = null,
            OfficeChartLayout? layout = null,
            IReadOnlyList<OfficeDiagnostic>? diagnostics = null,
            OfficeChartRadialLayout? radialLayout = null,
            double bubbleScalePercent = 100D,
            OfficeChartBubbleSizeMode bubbleSizeMode = OfficeChartBubbleSizeMode.Area,
            bool showNegativeBubbles = false) {
            Name = name ?? string.Empty;
            Title = title;
            ChartType = chartType;
            SourceData = data ?? throw new ArgumentNullException(nameof(data));
            RowIndex = rowIndex;
            ColumnIndex = columnIndex;
            OffsetX = offsetX;
            OffsetY = offsetY;
            Width = width;
            Height = height;
            Style = style;
            Layout = layout;
            Diagnostics = diagnostics ?? Array.Empty<OfficeDiagnostic>();
            RadialLayout = radialLayout ?? OfficeChartRadialLayout.Default;
            BubbleScalePercent = bubbleScalePercent;
            BubbleSizeMode = bubbleSizeMode;
            ShowNegativeBubbles = showNegativeBubbles;
        }

        /// <summary>The same chart at the visible cells its anchor covers.</summary>
        internal ExcelChartInfo At(in ExcelVisibleDrawingAnchor anchor) => new(Name, Title, ChartType, SourceData, anchor.Row, anchor.Column,
            anchor.OffsetX, anchor.OffsetY, anchor.Width, anchor.Height, Style, Layout, Diagnostics, RadialLayout, BubbleScalePercent,
            BubbleSizeMode, ShowNegativeBubbles);

        /// <summary>The same chart where the group around it shows it.</summary>
        internal ExcelChartInfo At(in Utilities.ExcelGroupedFramePlace place) => new(Name, Title, ChartType, SourceData, place.Row, place.Column,
            OfficeLength.Pixels(place.OffsetX), OfficeLength.Pixels(place.OffsetY), OfficeLength.Pixels(Math.Max(1, place.Width)),
            OfficeLength.Pixels(Math.Max(1, place.Height)), Style, Layout, Diagnostics, RadialLayout, BubbleScalePercent,
            BubbleSizeMode, ShowNegativeBubbles) { Absolute = place.Absolute, GroupAnchor = place.GroupAnchor };

        /// <summary>The same chart counted from another cell. Its place on the sheet stays.</summary>
        internal ExcelChartInfo AtCell(int row, int column) => new(Name, Title, ChartType, SourceData, row, column, OffsetX, OffsetY, Width, Height,
            Style, Layout, Diagnostics, RadialLayout, BubbleScalePercent, BubbleSizeMode, ShowNegativeBubbles) { Absolute = Absolute, GroupAnchor = GroupAnchor };

        /// <summary>
        /// The same chart on a sheet whose cells are stretched by these factors. The sheet scales the place of an absolute chart.
        /// <paramref name="groupCell"/> is where the cell of its group lies from the cell of the chart, in points.
        /// </summary>
        internal ExcelChartInfo Print(double horizontal, double vertical, bool sizesWithCells, (double X, double Y) groupCell) {
            var chart = (ExcelChartInfo)MemberwiseClone();
            if (GroupAnchor is { Row: > 0, Column: > 0 } group) {
                // The group keeps its size, and so does the place of the chart in it.
                (chart.OffsetX, chart.OffsetY) = (OfficeLength.Points((group.OffsetX * horizontal + group.X) * 0.75D + groupCell.X),
                    OfficeLength.Points((group.OffsetY * vertical + group.Y) * 0.75D + groupCell.Y));
                return chart;
            }
            (chart.OffsetX, chart.OffsetY) = (OfficeLength.Points(OffsetX.ToPoints() * horizontal), OfficeLength.Points(OffsetY.ToPoints() * vertical));
            if (sizesWithCells) (chart.Width, chart.Height) = (OfficeLength.Points(Width.ToPoints() * horizontal), OfficeLength.Points(Height.ToPoints() * vertical));
            return chart;
        }

        /// <summary>The place on the sheet in pixels, for a chart in a group that is not anchored to cells.</summary>
        internal (int X, int Y)? Absolute { get; private set; }

        /// <summary>The cell and offset that anchor the group around the chart, and the distance from the group's corner, in pixels.</summary>
        internal (int Row, int Column, int OffsetX, int OffsetY, double X, double Y)? GroupAnchor { get; private set; }

        /// <summary>Chart drawing name.</summary>
        public string Name { get; }

        /// <summary>Chart title text when present.</summary>
        public string? Title { get; }

        /// <summary>Detected chart type.</summary>
        public OfficeChartType ChartType { get; }

        /// <summary>Cached or worksheet-backed chart data. A series has its own chart type only when it differs from <see cref="ChartType"/>,
        /// and a negative bubble size reads as zero.</summary>
        public OfficeChartData Data => _data ??= SourceData.ToShared(ChartType);

        private OfficeChartData? _data;

        /// <summary>The values and native appearance <see cref="Data"/> is made from.</summary>
        internal ExcelChartData SourceData { get; }

        /// <summary>One-based worksheet row where the chart is anchored when known.</summary>
        public int RowIndex { get; private set; }

        /// <summary>One-based worksheet column where the chart is anchored when known.</summary>
        public int ColumnIndex { get; private set; }

        /// <summary>Horizontal offset from the anchor column.</summary>
        public OfficeLength OffsetX { get; private set; }

        /// <summary>Vertical offset from the anchor row.</summary>
        public OfficeLength OffsetY { get; private set; }

        /// <summary>Physical chart width when known.</summary>
        public OfficeLength Width { get; private set; }

        /// <summary>Physical chart height when known.</summary>
        public OfficeLength Height { get; private set; }

        /// <summary>Shared rendering style metadata extracted from the chart, when available.</summary>
        public OfficeChartStyle? Style { get; }

        /// <summary>Shared rendering layout metadata extracted from the chart, when available.</summary>
        public OfficeChartLayout? Layout { get; }

        /// <summary>Diagnostics for authored chart features that the shared image renderer approximates or cannot render yet.</summary>
        public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }

        /// <summary>Authored bubble diameter scale percentage; defaults to 100.</summary>
        public double BubbleScalePercent { get; }

        /// <summary>Whether source bubble sizes represent area or width.</summary>
        public OfficeChartBubbleSizeMode BubbleSizeMode { get; }

        /// <summary>Whether the source requests negative-size bubbles. Unsupported painting is diagnosed.</summary>
        public bool ShowNegativeBubbles { get; }

        /// <summary>Native pie rotation and doughnut hole geometry.</summary>
        public OfficeChartRadialLayout RadialLayout { get; }
    }
}
