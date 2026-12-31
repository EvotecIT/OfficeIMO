namespace OfficeIMO.Drawing;

// Treemap and sunburst charts. Tiles, rings and labels follow the PowerPoint exports of
// Sources/OfficeIMO.TestAssets/Documents/Charts/Hierarchy.
public static partial class OfficeChartDrawingRenderer {
    private const double HierarchyPlotMargin = 6D, HierarchyTitleGap = 4D;
    // Office keeps more room beside, above and below the legend than this renderer does, and places it nearer to the plot.
    private const double HierarchySideLegendExtra = 7.7D, HierarchyTopLegendExtra = 9D, HierarchyBottomLegendExtra = 7.7D;
    private const double HierarchyTopLegendOffset = 7.5D, HierarchyBottomLegendOffset = 6D;
    // The band over a group, and the distance of a label from the edges of its tile.
    private const double TileBannerHeight = 18.72D, TileInset = 3.6D;
    // Office labels a group of 42.9 points, but not one of 36.5.
    private const double LabelledGroupHeight = 40D;
    private const double TileGap = 0.1D;

    /// <summary>A name with a tile or a ring segment. The size is a share of the largest value.</summary>
    private sealed class HierarchyNode {
        internal HierarchyNode(string name, HierarchyNode? parent, int index, int row, int group) {
            Name = name; Parent = parent; Index = index; Row = row; Group = group; Level = parent == null ? 0 : parent.Level + 1;
        }

        internal string Name { get; }
        internal HierarchyNode? Parent { get; }
        /// <summary>The number of names before this one, a group before its members, by which files format it.</summary>
        internal int Index { get; }
        /// <summary>The place of its value; -1 for a group.</summary>
        internal int Row { get; }
        /// <summary>The place of its outermost name among the outermost names.</summary>
        internal int Group { get; }
        internal int Level { get; }
        internal double Size { get; set; }
        internal List<HierarchyNode> Children { get; } = new();
        internal OfficeColor Color { get; set; }
        internal OfficeChartPointStyle? Style { get; set; }
    }

    private static bool IsHierarchyChart(OfficeChartType kind) => kind is OfficeChartType.Treemap or OfficeChartType.Sunburst;

    /// <summary>
    /// Builds the names of a chart with nested categories in the order of their numbers. Neighbouring rows with the same outer name share a
    /// group, a blank outer name continues the group above, and a row without inner names is itself a member of the last named level.
    /// </summary>
    private static List<HierarchyNode> CreateHierarchy(IReadOnlyList<string> names, OfficeChartCategoryLevels? levels, IReadOnlyList<double> values) {
        var nodes = new List<HierarchyNode>();
        int outer = levels?.Outer.Count ?? 0, groups = 0;
        var cursors = new int[outer];
        var own = new string?[outer + 1];
        var open = new HierarchyNode?[outer];
        double largest = values.Where(IsFiniteChartValue).DefaultIfEmpty(0D).Max();
        for (int row = 0; row < names.Count && row < values.Count; row++) {
            int last = -1;
            for (int level = 0; level <= outer; level++) {
                own[level] = level == outer ? names[row] : ReadOuter(level, row);
                if (string.IsNullOrWhiteSpace(own[level])) own[level] = null; else last = level;
            }
            HierarchyNode? parent = null;
            bool fresh = false;
            for (int level = 0; level < last; level++) {
                if (own[level] is string name && (fresh || open[level]?.Name != name)) {
                    open[level] = Add(name, parent, -1);
                    fresh = true;
                } else if (fresh) open[level] = null;
                parent = open[level] ?? parent;
            }
            HierarchyNode leaf = Add(last < 0 ? string.Empty : own[last]!, parent, row);
            if (largest > 0D && IsFiniteChartValue(values[row]) && values[row] > 0D) leaf.Size = values[row] / largest;
            for (int level = Math.Max(0, last); level < outer; level++) open[level] = null;
        }
        // Members come after their group.
        for (int index = nodes.Count - 1; index >= 0; index--)
            if (nodes[index].Parent is { } group) group.Size += nodes[index].Size;
        return nodes;

        string? ReadOuter(int level, int row) {
            IReadOnlyList<OfficeChartCategoryGroup> starts = levels!.Outer[outer - 1 - level];
            string? found = null;
            for (; cursors[level] < starts.Count && starts[cursors[level]].Start <= row; cursors[level]++)
                if (starts[cursors[level]].Start == row) found = starts[cursors[level]].Name;
            return found;
        }

        HierarchyNode Add(string name, HierarchyNode? parent, int row) {
            var node = new HierarchyNode(name, parent, nodes.Count, row, parent?.Group ?? groups++);
            parent?.Children.Add(node);
            nodes.Add(node);
            return node;
        }
    }

    private static void AddHierarchy(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout, double width, double height, double contentTop) {
        if (snapshot.Data.Series.Count == 0 || snapshot.Data.Categories.Count == 0) return;
        OfficeChartStyle style = snapshot.Style;
        IReadOnlyList<OfficeChartHierarchyLook>? looks = layout.PlotDetails?.Calculation?.Hierarchies;
        // Office draws the series over each other, each with the whole plot, and names those of the first in the legend.
        List<List<HierarchyNode>> hierarchies = snapshot.Data.Series.Select(CreateNodes).ToList();
        List<HierarchyNode> outermost = hierarchies[0].Where(node => node.Parent == null).ToList();
        if (!hierarchies.Exists(nodes => nodes.Exists(node => node.Size > 0D))) return;

        OfficeChartHierarchyLook? GetLook(int index) => looks != null && index < looks.Count ? looks[index] : null;

        List<HierarchyNode> CreateNodes(OfficeSeries series, int index) {
            OfficeChartHierarchyLook? look = GetLook(index);
            List<HierarchyNode> nodes = layout.PlotDetails?.Calculation?.Names.TryGetValue(index, out OfficeChartSeriesNames? names) == true
                ? CreateHierarchy(names.Names, names.Levels, series.Values)
                : CreateHierarchy(snapshot.Data.Categories, layout.PlotDetails?.CategoryLevels, series.Values);
            foreach (HierarchyNode node in nodes) {
                // A look counts for the members of a group too.
                OfficeChartPointStyle? own = look == null ? GetPointStyle(series, node.Row) : look.Styles.TryGetValue(node.Index, out OfficeChartPointStyle? stored) ? stored : null;
                node.Style = OfficeChartPointStyle.Inherit(own, node.Parent != null ? node.Parent.Style : series.SeriesStyle);
                node.Color = node.Style?.FillColor ?? (look == null ? series.Color ?? GetSeriesColor(style, node.Group)
                    : look.Colors.Count > 0 ? look.Colors[node.Group % look.Colors.Count] : GetSeriesColor(style, snapshot.Data.Series, index));
            }
            return nodes;
        }

        string[] names = outermost.Select(node => node.Name).ToArray();
        var shown = new HashSet<int>(GetCategoryLegendIndexes(names, layout));
        List<OfficeSeries> legend = outermost.Select((node, index) => new OfficeSeries(node.Name, new[] { 0D }) {
            Color = node.Color, SeriesStyle = node.Style, ShowInLegend = shown.Contains(index), ChartType = OfficeChartType.ColumnClustered
        }).ToList();
        double titleBottom = contentTop;
        double topBand = layout.LegendPosition == OfficeChartLegendPosition.Top ? GetSeriesLegendBandHeight(legend, width - 16D, layout) : 0D;
        double bottomBand = layout.LegendPosition == OfficeChartLegendPosition.Bottom ? GetSeriesLegendBandHeight(legend, width - 16D, layout) : 0D;
        double legendWidth = GetSeriesLegendWidth(legend, width, layout);
        bool office = IsOfficeChart(layout) && layout.LegendLayout == null;
        if (office && legendWidth > 0D) legendWidth += HierarchySideLegendExtra;
        bool legendLeft = layout.LegendPosition == OfficeChartLegendPosition.Left;
        double margin = Math.Min(HierarchyPlotMargin, Math.Min(width, height) / 10D);
        // Below a title the plot starts closer than at the edge of the chart.
        double top = titleBottom + topBand + (titleBottom + topBand > 0D ? Math.Min(HierarchyTitleGap, margin) : margin) +
            (office && topBand > 0D ? HierarchyTopLegendExtra : 0D);
        var plot = new ChartPlotBounds((legendLeft ? legendWidth : 0D) + margin, top, width - legendWidth - 2D * margin,
            height - top - margin - (bottomBand > 0D ? bottomBand + (office ? HierarchyBottomLegendExtra : OfficeLegendExtraHeight) : 0D));
        if (layout.PlotAreaLayout is OfficeChartManualLayout placed) {
            (double left, double placedWidth) = placed.Resolve(horizontal: true, width, plot.Left, plot.Width);
            (double placedTop, double placedHeight) = placed.Resolve(horizontal: false, height, plot.Top, plot.Height);
            plot = new ChartPlotBounds(left, placedTop, placedWidth, placedHeight);
        }
        if (plot.Width > 0D && plot.Height > 0D) {
            AddAreaFill(drawing, style.PlotAreaFill, plot.Left, plot.Top, plot.Width, plot.Height);
            if (style.PlotAreaBackgroundColor.HasValue || style.PlotAreaBorderColor.HasValue)
                AddShape(drawing, OfficeShape.Rectangle(plot.Width, plot.Height), plot.Left, plot.Top, style.PlotAreaFill == null ? style.PlotAreaBackgroundColor : null, style.PlotAreaBorderColor,
                    style.PlotAreaBorderColor.HasValue ? style.PlotAreaBorderWidth?.ToPoints() ?? 0.75D : 0D, style.PlotAreaBorderDashStyle ?? OfficeStrokeDashStyle.Solid);
            // The labels of every series stay above all tiles and rings, also above the outlines of neighbouring ones.
            var texts = new List<Action>();
            for (int index = 0; index < hierarchies.Count; index++) {
                List<HierarchyNode> nodes = hierarchies[index];
                if (!nodes.Exists(node => node.Size > 0D)) continue;
                OfficeChartHierarchyLook? look = GetLook(index);
                var labels = new HierarchyLabels(drawing, layout, style, snapshot.Data.Series[index], index, nodes, look);
                List<HierarchyNode> own = nodes.Where(node => node.Parent == null).ToList();
                if (snapshot.ChartType == OfficeChartType.Treemap) AddTreemap(drawing, own, plot, labels, look?.ParentLabels ?? OfficeChartParentLabels.Overlapping, texts);
                else AddSunburst(drawing, own, nodes, plot, labels, texts);
            }
            foreach (Action text in texts) text();
        }

        if (layout.LegendLayout is OfficeChartManualLayout legendLayout)
            AddPlacedSeriesLegend(drawing, legend, legendLayout, width, height, titleBottom, topBand, bottomBand, legendWidth, plot.Top, plot.Height, style, layout, OfficeChartType.ColumnClustered);
        else if (layout.OverlayLegend)
            AddOverlaySeriesLegend(drawing, legend, plot.Left, plot.Top, plot.Width, plot.Height, style, layout, OfficeChartType.ColumnClustered);
        else if (topBand + bottomBand > 0D)
            AddSeriesLegendBand(drawing, legend, 8D, topBand > 0D ? titleBottom + 2D + (office ? HierarchyTopLegendOffset : 0D)
                : height - bottomBand + 2D - (office ? HierarchyBottomLegendOffset : 0D), Math.Max(1D, width - 16D), style, layout, OfficeChartType.ColumnClustered);
        else
            AddSeriesLegend(drawing, legend, legendLeft ? 6D : width - legendWidth + 6D, plot.Top, Math.Max(0D, legendWidth - 12D), Math.Max(20D, plot.Height), style, layout, OfficeChartType.ColumnClustered);
    }

    private static void AddTreemap(OfficeDrawing drawing, List<HierarchyNode> outermost, ChartPlotBounds plot, HierarchyLabels labels, OfficeChartParentLabels parents, List<Action> texts) {
        PlaceTiles(outermost, plot, AddTile);

        void AddTile(HierarchyNode node, ChartPlotBounds area) {
            if (!(area.Width > 0D) || !(area.Height > 0D)) return;
            if (node.Children.Count == 0) {
                double gap = Math.Min(TileGap, Math.Min(area.Width, area.Height) / 4D);
                AddStyledPointShape(drawing, OfficeShape.Rectangle(area.Width - 2D * gap, area.Height - 2D * gap), area.Left + gap, area.Top + gap, node.Color, node.Style, null, 0D);
                texts.Add(() => labels.DrawInTile(node, area, parent: false));
                return;
            }
            // Only outermost groups have a label, and only where they are high enough.
            if (node.Parent == null && parents != OfficeChartParentLabels.None && area.Height >= LabelledGroupHeight) {
                bool banner = parents == OfficeChartParentLabels.Banner;
                ChartPlotBounds band = banner ? new ChartPlotBounds(area.Left, area.Top, area.Width, TileBannerHeight) : area;
                texts.Add(() => labels.DrawInTile(node, band, parent: true));
                if (banner) area = new ChartPlotBounds(area.Left, area.Top + TileBannerHeight, area.Width, area.Height - TileBannerHeight);
            }
            PlaceTiles(node.Children, area, AddTile);
        }
    }

    /// <summary>Divides an area by size, the largest first. Tiles fill a column at the left of a wide area or a row at the top of a tall one as long
    /// as the worst of them does not move further from a square; the others share what is left.</summary>
    private static void PlaceTiles(List<HierarchyNode> nodes, ChartPlotBounds area, Action<HierarchyNode, ChartPlotBounds> place) {
        HierarchyNode[] sorted = nodes.Where(node => node.Size > 0D).OrderByDescending(node => node.Size).ToArray();
        var remaining = new double[sorted.Length + 1];
        for (int index = sorted.Length - 1; index >= 0; index--) remaining[index] = remaining[index + 1] + sorted[index].Size;
        double left = area.Left, top = area.Top, width = area.Width, height = area.Height;
        for (int first = 0; first < sorted.Length;) {
            bool column = width >= height;
            double total = remaining[first], sum = sorted[first].Size;
            double worst = GetWorstShape(sum, sum, sum, total, width, height);
            int end = first + 1;
            for (; end < sorted.Length; end++) {
                double next = GetWorstShape(sorted[first].Size, sorted[end].Size, sum + sorted[end].Size, total, width, height);
                if (!(next <= worst)) break;
                (worst, sum) = (next, sum + sorted[end].Size);
            }
            double thickness = end == sorted.Length ? column ? width : height : (column ? width : height) * Math.Min(1D, sum / total);
            double offset = 0D;
            for (int index = first; index < end; index++) {
                double length = (column ? height : width) * sorted[index].Size / sum;
                place(sorted[index], column ? new ChartPlotBounds(left, top + offset, thickness, length) : new ChartPlotBounds(left + offset, top, length, thickness));
                offset += length;
            }
            if (column) { left += thickness; width -= thickness; } else { top += thickness; height -= thickness; }
            first = end;
        }
    }

    // How far width divided by height is from that of a square in the worst tile of a row. Those between the largest and the smallest one are never the worst.
    private static double GetWorstShape(double largest, double smallest, double sum, double total, double width, double height) {
        return Math.Max(Distance(largest), Distance(smallest));

        double Distance(double size) {
            double thickness = sum / total, length = size / sum;
            return Math.Abs((width >= height ? width * thickness / (height * length) : width * length / (height * thickness)) - 1D);
        }
    }

    private static void AddSunburst(OfficeDrawing drawing, List<HierarchyNode> outermost, List<HierarchyNode> nodes, ChartPlotBounds plot, HierarchyLabels labels, List<Action> texts) {
        int levels = nodes.Where(node => node.Size > 0D).Max(node => node.Level) + 1;
        double radius = Math.Min(plot.Width, plot.Height) / 2D, ring = radius / (levels + 1);
        double centerX = plot.Left + plot.Width / 2D, centerY = plot.Top + plot.Height / 2D;
        // Clockwise from the top.
        AddRing(outermost, 0D, 2D * Math.PI);

        void AddRing(List<HierarchyNode> members, double start, double sweep) {
            double total = members.Sum(member => member.Size);
            // Of equal ones the last comes first.
            foreach (HierarchyNode node in Enumerable.Reverse(members).Where(member => member.Size > 0D).OrderByDescending(member => member.Size)) {
                double inner = ring * (node.Level + 1), share = sweep * node.Size / total, from = start;
                AddDoughnutSlice(drawing, centerX, centerY, inner + ring, inner, from - Math.PI / 2D, share, node.Color, node.Style, separated: false);
                texts.Add(() => labels.DrawInRing(node, centerX, centerY, inner, ring, from, share));
                AddRing(node.Children, start, share);
                start += share;
            }
        }
    }

    /// <summary>Draws the labels of a treemap or sunburst chart.</summary>
    private sealed class HierarchyLabels {
        private readonly OfficeDrawing _drawing;
        private readonly OfficeChartLayout _layout;
        private readonly OfficeChartStyle _style;
        private readonly OfficeSeries _series;
        private readonly int _index;
        private readonly OfficeChartHierarchyLook? _look;
        private readonly OfficeChartSourceFormats? _names;

        internal HierarchyLabels(OfficeDrawing drawing, OfficeChartLayout layout, OfficeChartStyle style, OfficeSeries series, int index, List<HierarchyNode> nodes, OfficeChartHierarchyLook? look) {
            (_drawing, _layout, _style, _index, _look, _names) = (drawing, layout, style, index, look, layout.PlotDetails?.CategoryFormats);
            // Labels are counted like nodes, so the series they belong to has a value for each.
            _series = series.WithNodeValues(nodes.Select(node => node.Row < 0 ? double.NaN : series.Values[node.Row]).ToArray(), nodes.Select(node => node.Row).ToArray());
        }

        // The text of a label broken into lines of at most this width, or null without one.
        private List<List<OfficeLabelText>>? CreateLines(HierarchyNode node, double available, out OfficeChartStyle style, out double lineHeight) {
            style = _style;
            lineHeight = 0D;
            if (!(available > 0D) || !ShouldShowDataLabel(_layout, _index, node.Index)) return null;
            OfficeChartLabelSettings? settings = GetLabelSettings(_layout, _index, node.Index);
            OfficeChartLayout layout = settings?.ApplyTo(_layout) ?? _layout;
            style = settings?.ApplyTo(_style) ?? _style;
            bool group = node.Children.Count > 0;
            if (group) {
                // Office shows no value of a group, and nothing when only its own label asks for one.
                if (layout.ShowDataLabelValues && _layout.DataLabelOverrides?.ContainsKey((_index, node.Index)) == true) return null;
                layout = layout with { ShowDataLabelValues = false };
            }
            List<OfficeLabelText>? text = GetOfficeLabelText(layout, style, settings, _series, node.Index,
                group ? node.Name : FormatCategory(node.Name, _names?[node.Row], layout), null, _series.Values[node.Index]);
            if (text == null) {
                ReportRenderApproximation(node.Name, "A data label too large for the chart was omitted. The data point is still drawn.");
                return null;
            }
            if (text.All(run => string.IsNullOrWhiteSpace(run.Text))) return null;
            // The labels of a file keep the colour Office gives them, which it does not choose by their box.
            OfficeColor? readable = _look == null ? style.DataLabelTextColor.HasValue ? null : GetReadableDataLabelColor(GetLabelBackdrop(node, style))
                : _look.DarkText is OfficeColor dark && style.DataLabelTextColor == _style.DataLabelTextColor && IsPale(node.Style?.FillColor) ? dark : null; // a single label can have a colour of its own
            if (readable is OfficeColor color) text = text.Select(run => run with { Color = color }).ToList();
            lineHeight = text.Max(run => run.FontSize) * LabelLineHeight;
            return BreakOfficeLabelText(text, available, out _);
        }

        // What a label lies on: its own box, over its tile, over the plot area and the chart, which is shown on white where it is transparent.
        private static OfficeColor GetLabelBackdrop(HierarchyNode node, OfficeChartStyle style) {
            OfficeColor backdrop = CompositeLabelFill(style.BackgroundColor, OfficeColor.White);
            if (style.PlotAreaBackgroundColor is OfficeColor plot) backdrop = CompositeLabelFill(plot, backdrop);
            if (node.Style?.NoFill != true) backdrop = CompositeLabelFill(node.Color, backdrop);
            return CompositeLabelFill(style.DataLabelFillColor ?? backdrop, backdrop);
        }

        // Automatic colours keep light text, also the pale ones.
        private static bool IsPale(OfficeColor? fill) => fill is OfficeColor color && 299 * color.R + 587 * color.G + 114 * color.B > 150_000;

        /// <summary>Draws the label of a group at the top left of its area, and that of a member at the bottom left of its tile.</summary>
        internal void DrawInTile(HierarchyNode node, ChartPlotBounds area, bool parent) {
            double available = area.Width - 2D * TileInset, room = area.Height - 2D * TileInset;
            if (CreateLines(node, available, out OfficeChartStyle style, out double lineHeight) is not { } lines) return;
            int fitting = Math.Max(parent ? 1 : 0, (int)Math.Floor(room / lineHeight + 0.01D));
            if (fitting == 0) return;
            CutOfficeLabelLines(lines, fitting, available);
            double width = lines.Max(GetOfficeLineWidth), height = lines.Count * lineHeight;
            if (width > available + 0.01D) return;
            Draw(lines, style, area.Left + TileInset, parent ? area.Top + TileInset : area.Top + area.Height - TileInset - height, width, height, lineHeight, 0D);
        }

        /// <summary>Draws a label in the middle of its segment, along the radius, where the inner edge of the segment is long enough for its lines.</summary>
        internal void DrawInRing(HierarchyNode node, double centerX, double centerY, double inner, double ring, double start, double sweep) {
            // No text is this low, so the many thin segments of a large chart are not measured.
            double room = sweep < Math.PI ? 2D * inner * Math.Tan(sweep / 2D) : double.PositiveInfinity;
            if (room < 1D) return;
            if (CreateLines(node, ring, out OfficeChartStyle style, out double lineHeight) is not { } lines) return;
            double width = lines.Max(GetOfficeLineWidth), height = lines.Count * lineHeight;
            if (width > ring + 0.01D || room < height) return;
            double middle = start + sweep / 2D, radius = inner + ring / 2D;
            // Text on the left half runs towards the centre, so it is never upside down.
            double degrees = middle * 180D / Math.PI - (middle <= Math.PI + 1E-9D ? 90D : 270D);
            Draw(lines, style, centerX + Math.Sin(middle) * radius - width / 2D, centerY - Math.Cos(middle) * radius - height / 2D, width, height, lineHeight, degrees);
        }

        private void Draw(List<List<OfficeLabelText>> lines, OfficeChartStyle style, double left, double top, double width, double height, double lineHeight, double degrees) {
            double centerX = left + width / 2D, centerY = top + height / 2D;
            double angle = degrees * Math.PI / 180D, cos = Math.Cos(angle), sin = Math.Sin(angle);
            OfficePoint Turn(double x, double y) => new(centerX + cos * (x - centerX) - sin * (y - centerY), centerY + sin * (x - centerX) + cos * (y - centerY));
            if (HasVisibleDataLabelBox(style))
                AddPolygonShape(_drawing, new[] { Turn(left, top), Turn(left + width, top), Turn(left + width, top + height), Turn(left, top + height) },
                    style.DataLabelFillColor, style.DataLabelBorderColor, style.DataLabelBorderColor.HasValue ? style.DataLabelBorderWidth?.ToPoints() ?? 0.75D : 0D,
                    dashStyle: style.DataLabelBorderDashStyle ?? OfficeStrokeDashStyle.Solid);
            foreach (List<OfficeLabelText> line in lines) {
                double x = centerX - GetOfficeLineWidth(line) / 2D;
                foreach (OfficeLabelText run in line) {
                    OfficePoint center = Turn(x + run.Width / 2D, top + lineHeight / 2D);
                    // A box as wide as the text would cut it where a font draws it a little wider. The box of text that is not turned stays inside the chart.
                    double box = run.Width + 2D * run.FontSize;
                    if (degrees == 0D) box = Math.Min(box, 2D * Math.Min(center.X, _drawing.Width - center.X));
                    if (box > 0D) AddTurnedText(_drawing, run.Text, center.X, center.Y, box, lineHeight, degrees, new OfficeFontInfo(run.FontFamily, run.FontSize, run.FontStyle), run.Color);
                    x += run.Width;
                }
                top += lineHeight;
            }
        }
    }
}
