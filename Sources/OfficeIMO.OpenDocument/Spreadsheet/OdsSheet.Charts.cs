using OfficeIMO.Spreadsheet;

namespace OfficeIMO.OpenDocument;

/// <summary>How an ODF chart is drawn beyond its type.</summary>
/// <param name="IsDeep">Whether the series of a three-dimensional chart stand behind each other.</param>
/// <param name="SolidType">The shape of three-dimensional bars.</param>
/// <param name="EmptyCells">What an empty value cell becomes, or none for the default of the chart type.</param>
/// <param name="HasCandleSticks">Whether bars show the opening and closing values of a stock chart.</param>
/// <param name="AngleOffset">Where the first slice starts, in degrees against the clock from the right, or none for the top.</param>
/// <param name="HolePercent">The hole of a doughnut as a part of its diameter, or none for the choice of the application.</param>
internal readonly record struct OdsChartForm(bool IsDeep, string? SolidType = null, string? EmptyCells = null, bool HasCandleSticks = false,
    double? AngleOffset = null, double? HolePercent = null);

public sealed partial class OdsSheet {
    /// <summary>
    /// Adds a bounded chart linked to existing ODS cells and anchored in this sheet. Native authoring supports column, bar, line, area and
    /// pie charts in their flat and three-dimensional forms, stacked ones included, and radar, scatter, doughnut and stock charts; other chart types throw
    /// <see cref="NotSupportedException"/>. A scatter chart takes its X values from <paramref name="categoriesAddress"/>. A stock chart
    /// needs the high, low and closing values in this order, and optionally the opening values before them.
    /// </summary>
    public OdsChart AddChart(OfficeChartType type, string categoriesAddress,
        IReadOnlyList<OdsChartSeries> series, long anchorRow, long anchorColumn,
        OfficeRect bounds, string? title = null, string? name = null) =>
        AddChart(type, categoriesAddress, series, anchorRow, anchorColumn, bounds, title, name,
            new OdsChartForm(type is OfficeChartType.Line3D or OfficeChartType.Area3D, HasCandleSticks: true));

    internal OdsChart AddChart(OfficeChartType type, string categoriesAddress,
        IReadOnlyList<OdsChartSeries> series, long anchorRow, long anchorColumn,
        OfficeRect bounds, string? title, string? name, OdsChartForm form) {
        bool bubble = type == OfficeChartType.Bubble && series?.All(static item => item?.DomainAddress != null && item.SecondDomainAddress != null) == true;
        if (!bubble && !IsSupportedChartType(type)) throw new NotSupportedException($"ODS chart authoring does not support {type} charts.");
        ArgumentOutOfRangeException.ThrowIfNegative(anchorRow);
        ArgumentOutOfRangeException.ThrowIfNegative(anchorColumn);
        if (series == null || series.Count < 1 || series.Count > OdsChart.MaximumSeries)
            throw new ArgumentException("A chart requires one to 256 series.", nameof(series));
        if (type is OfficeChartType.Pie or OfficeChartType.Pie3D && series.Count != 1)
            throw new ArgumentException("A pie chart requires one series.", nameof(series));
        if (type == OfficeChartType.Stock) {
            // ODF names the lowest value before the highest one.
            if (series.Count is not (3 or 4))
                throw new ArgumentException("A stock chart requires three series (high, low, close) or four series (open, high, low, close).", nameof(series));
            series = series.Count == 3 ? new[] { series[1], series[0], series[2] } : new[] { series[0], series[2], series[1], series[3] };
        }
        int pointCount = ValidateChartRange(categoriesAddress, nameof(categoriesAddress), singleCell: false);
        foreach (OdsChartSeries item in series) {
            if (item == null) throw new ArgumentException("Chart series cannot be null.", nameof(series));
            if (bubble) {
                pointCount = ValidateChartRange(item.ValuesAddress, nameof(series), singleCell: false);
                if (ValidateChartRange(item.DomainAddress!, nameof(series), singleCell: false) != pointCount
                    || ValidateChartRange(item.SecondDomainAddress!, nameof(series), singleCell: false) != pointCount)
                    throw new ArgumentException("A bubble series requires as many X and Y values as sizes.", nameof(series));
            } else if (ValidateChartRange(item.ValuesAddress, nameof(series), singleCell: false) != pointCount)
                throw new ArgumentException("Each chart series must match the category count.", nameof(series));
            if (type == OfficeChartType.Scatter && item.DomainAddress != null && ValidateChartRange(item.DomainAddress, nameof(series), singleCell: false) != pointCount)
                throw new ArgumentException("A scatter series requires as many X values as Y values.", nameof(series));
            if (item.LabelAddress != null) ValidateChartRange(item.LabelAddress, nameof(series), singleCell: true);
            if (item.PointStyles != null && item.PointStyles.Count != pointCount)
                throw new ArgumentException("Point-style count must match the category count.", nameof(series));
            if (!TakesPointStyles(item.Kind ?? type) && item.PointStyles?.Any(OdsChartPointStyles.HasAppearanceOverride) == true)
                throw new NotSupportedException("Native point styles are supported on columns, bars and slices.");
            if (pointCount > OdsChartPointStyles.MaximumPoints && item.PointStyles?.Any(OdsChartPointStyles.HasAppearanceOverride) == true)
                throw new NotSupportedException("Native point styles are supported on series of up to 4096 points.");
            OdsChartPointStyles.Validate(item.PointStyles);
        }
        double x = bounds.Left.ToPoints(), y = bounds.Top.ToPoints(), width = bounds.Width.ToPoints(), height = bounds.Height.ToPoints();
        if (x < 0 || y < 0 || width <= 0 || height <= 0 || width > 1500 || height > 1500)
            throw new ArgumentOutOfRangeException(nameof(bounds), "Chart bounds require positive sizes up to 1500 points.");
        if (title?.Length > 32767) throw new ArgumentOutOfRangeException(nameof(title));
        OdsCell anchor = Cell(anchorRow, anchorColumn);
        if (anchor.IsCovered) throw new InvalidOperationException("A chart cannot be anchored in a covered cell.");

        var occupiedDirectories = new HashSet<string>(StringComparer.Ordinal);
        foreach (OdfPackageEntry entry in _document.Package.Entries) {
            int separator = entry.Name.IndexOf('/');
            if (separator >= 0) occupiedDirectories.Add(entry.Name.Substring(0, separator + 1));
        }
        int ordinal = 1;
        string directory;
        do { directory = "Object " + ordinal++.ToString(CultureInfo.InvariantCulture) + "/"; }
        while (occupiedDirectories.Contains(directory));
        string chartClass = GetChartClass(type);
        bool radial = type is OfficeChartType.Pie or OfficeChartType.Pie3D or OfficeChartType.Doughnut;
        bool hasSecondaryAxis = series.Any(static item => item.IsSecondary);
        string chartName = string.IsNullOrWhiteSpace(name) ? "Chart " + (ordinal - 1).ToString(CultureInfo.InvariantCulture) : name!;
        XNamespace chart = OdfNamespaces.Chart;
        XElement Axis(string dimension, string axisName, string styleName, XElement? categories = null) =>
            new XElement(chart + "axis", new XAttribute(chart + "dimension", dimension),
                new XAttribute(chart + "name", axisName), new XAttribute(chart + "style-name", styleName), categories);
        XElement plot = new XElement(chart + "plot-area", new XAttribute(chart + "style-name", "PlotStyle"),
            Axis("x", "primary-x", "AxisStyle",
                type is OfficeChartType.Scatter or OfficeChartType.Bubble ? null
                    : new XElement(chart + "categories", new XAttribute(OdfNamespaces.Table + "cell-range-address", categoriesAddress))),
            Axis("y", "primary-y", radial ? "SliceAxisStyle" : "AxisStyle"),
            hasSecondaryAxis ? Axis("y", "secondary-y", "SecondaryAxisStyle") : null);
        var pointStyleDefinitions = new List<XElement>();
        var hatchDefinitions = new List<XElement>();
        for (int seriesIndex = 0; seriesIndex < series.Count; seriesIndex++) {
            OdsChartSeries item = series[seriesIndex];
            var output = new XElement(chart + "series",
                new XAttribute(chart + "values-cell-range-address", item.ValuesAddress),
                new XAttribute(chart + "class", type == OfficeChartType.Doughnut ? "chart:circle" : item.Kind.HasValue ? GetChartClass(item.Kind.Value) : chartClass));
            // Calc keeps authored data-point styles only when their series has a chart style.
            if (item.PointStyles?.Any(OdsChartPointStyles.HasAppearanceOverride) == true) {
                string seriesStyleName = "ChartSeries" + seriesIndex.ToString(CultureInfo.InvariantCulture);
                output.SetAttributeValue(chart + "style-name", seriesStyleName);
                pointStyleDefinitions.Add(new XElement(OdfNamespaces.Style + "style",
                    new XAttribute(OdfNamespaces.Style + "name", seriesStyleName),
                    new XAttribute(OdfNamespaces.Style + "family", "chart")));
            }
            if (type == OfficeChartType.Scatter) {
                // Later series without a domain share the X values of the first one.
                string xAddress = seriesIndex == 0 ? categoriesAddress : item.DomainAddress ?? categoriesAddress;
                if (seriesIndex == 0 || xAddress != categoriesAddress)
                    output.Add(new XElement(chart + "domain", new XAttribute(OdfNamespaces.Table + "cell-range-address", xAddress)));
                string seriesStyleName = "ChartSeries" + seriesIndex.ToString(CultureInfo.InvariantCulture);
                output.SetAttributeValue(chart + "style-name", seriesStyleName);
                pointStyleDefinitions.Add(new XElement(OdfNamespaces.Style + "style",
                    new XAttribute(OdfNamespaces.Style + "name", seriesStyleName),
                    new XAttribute(OdfNamespaces.Style + "family", "chart"),
                    new XElement(OdfNamespaces.Style + "chart-properties", new XAttribute(chart + "symbol-type", item.ShowsSymbols ? "automatic" : "none")),
                    item.ConnectsPoints ? null : new XElement(OdfNamespaces.Style + "graphic-properties", new XAttribute(OdfNamespaces.Draw + "stroke", "none"))));
            }
            if (bubble) {
                // The first domain holds the Y values, the second one the X values.
                output.Add(new XElement(chart + "domain", new XAttribute(OdfNamespaces.Table + "cell-range-address", item.DomainAddress!)),
                    new XElement(chart + "domain", new XAttribute(OdfNamespaces.Table + "cell-range-address", item.SecondDomainAddress!)));
            }
            if (!radial) output.SetAttributeValue(chart + "attached-axis", item.IsSecondary ? "secondary-y" : "primary-y");
            if (item.LabelAddress != null)
                output.SetAttributeValue(chart + "label-cell-address", item.LabelAddress);
            OdsChartPointStyles.Write(item.PointStyles, pointCount, seriesIndex,
                output, pointStyleDefinitions, hatchDefinitions);
            plot.Add(output);
        }
        if (type == OfficeChartType.Stock) {
            void AddStockStyle(string element, string styleName, string? fill) {
                plot.Add(new XElement(chart + element, new XAttribute(chart + "style-name", styleName)));
                pointStyleDefinitions.Add(new XElement(OdfNamespaces.Style + "style",
                    new XAttribute(OdfNamespaces.Style + "name", styleName), new XAttribute(OdfNamespaces.Style + "family", "chart"),
                    new XElement(OdfNamespaces.Style + "graphic-properties",
                        new XAttribute(OdfNamespaces.Draw + "stroke", "solid"), new XAttribute(OdfNamespaces.Svg + "stroke-color", "#000000"),
                        fill == null ? null : new object[] {
                            new XAttribute(OdfNamespaces.Draw + "fill", "solid"), new XAttribute(OdfNamespaces.Draw + "fill-color", fill)
                        })));
            }
            if (form.HasCandleSticks && series.Count == 4) {
                AddStockStyle("stock-gain-marker", "StockGainStyle", "#FFFFFF");
                AddStockStyle("stock-loss-marker", "StockLossStyle", "#000000");
            }
            AddStockStyle("stock-range-line", "StockRangeStyle", null);
        }
        var chartElement = new XElement(chart + "chart",
            new XAttribute(chart + "class", chartClass),
            new XAttribute(chart + "style-name", "ChartStyle"),
            new XAttribute(OdfNamespaces.Svg + "width", OdfLength.From(bounds.Width).ToString()),
            new XAttribute(OdfNamespaces.Svg + "height", OdfLength.From(bounds.Height).ToString()));
        if (!string.IsNullOrEmpty(title)) {
            var paragraph = new XElement(OdfNamespaces.Text + "p");
            OdfTextCodec.Append(paragraph, title);
            chartElement.Add(new XElement(chart + "title", paragraph));
        }
        chartElement.Add(plot);
        var root = new XElement(OdfNamespaces.Office + "document-content");
        OdfXmlCodec.AddStandardNamespaces(root);
        root.SetAttributeValue(XNamespace.Xmlns + "chart", chart.NamespaceName);
        root.SetAttributeValue(OdfNamespaces.Office + "version", _document.Version.ToToken());
        bool stacked = type is OfficeChartType.ColumnStacked or OfficeChartType.BarStacked or OfficeChartType.LineStacked or OfficeChartType.AreaStacked
            or OfficeChartType.Column3DStacked or OfficeChartType.Bar3DStacked or OfficeChartType.Area3DStacked;
        bool percentage = type is OfficeChartType.ColumnStacked100 or OfficeChartType.BarStacked100 or OfficeChartType.LineStacked100
            or OfficeChartType.AreaStacked100 or OfficeChartType.Column3DStacked100 or OfficeChartType.Bar3DStacked100 or OfficeChartType.Area3DStacked100;
        XElement PlotProperties() => new XElement(OdfNamespaces.Style + "chart-properties",
            new XAttribute(chart + "stacked", stacked ? "true" : "false"),
            new XAttribute(chart + "percentage", percentage ? "true" : "false"),
            new XAttribute(chart + "three-dimensional", IsThreeDimensional(type) ? "true" : "false"),
            form.IsDeep ? new XAttribute(chart + "deep", "true") : null,
            form.SolidType == null ? null : new XAttribute(chart + "solid-type", form.SolidType),
            form.AngleOffset is not { } offset ? null : new XAttribute(chart + "angle-offset", offset.ToString("R", CultureInfo.InvariantCulture)),
            form.HolePercent is not { } hole ? null : new XAttribute(chart + "hole-size", hole.ToString("R", CultureInfo.InvariantCulture) + "%"),
            form.EmptyCells == null ? null : new XAttribute(chart + "treat-empty-cells", form.EmptyCells),
            type != OfficeChartType.Stock ? null : new XAttribute(chart + "japanese-candle-stick", form.HasCandleSticks && series.Count == 4 ? "true" : "false"),
            // Bars of the second axis stand in front of the others, as they do in Excel.
            hasSecondaryAxis ? new XAttribute(chart + "group-bars-per-axis", "true") : null,
            chartClass != "chart:bar" ? null : new XAttribute(chart + "vertical", type is OfficeChartType.BarClustered or OfficeChartType.BarStacked
                or OfficeChartType.BarStacked100 or OfficeChartType.Bar3DClustered or OfficeChartType.Bar3DStacked or OfficeChartType.Bar3DStacked100
                    ? "true" : "false"));
        XElement ChartStyle(string styleName, params object?[] content) => new XElement(OdfNamespaces.Style + "style",
            new XAttribute(OdfNamespaces.Style + "name", styleName), new XAttribute(OdfNamespaces.Style + "family", "chart"), content);
        XElement AxisStyle(string styleName, params object?[] more) => ChartStyle(styleName,
            new XElement(OdfNamespaces.Style + "chart-properties", new XAttribute(chart + "display-label", radial ? "false" : "true"), more));
        root.Add(new XElement(OdfNamespaces.Office + "automatic-styles",
            ChartStyle("ChartStyle", PlotProperties(),
                new XElement(OdfNamespaces.Style + "graphic-properties",
                    new XAttribute(OdfNamespaces.Draw + "fill", "solid"),
                    new XAttribute(OdfNamespaces.Draw + "fill-color", "#FFFFFF"),
                    new XAttribute(OdfNamespaces.Draw + "stroke", "none"))),
            // Stacking and depth are settings of the plot area, not of the whole chart.
            ChartStyle("PlotStyle", PlotProperties()),
            AxisStyle("AxisStyle"),
            // Slices run against the clock unless the direction of their axis is reversed.
            radial ? AxisStyle("SliceAxisStyle", new XAttribute(chart + "reverse-direction", "true")) : null,
            hasSecondaryAxis ? AxisStyle("SecondaryAxisStyle", new XAttribute(chart + "axis-position", "end")) : null,
            pointStyleDefinitions),
            new XElement(OdfNamespaces.Office + "body",
                new XElement(OdfNamespaces.Office + "chart", chartElement)));
        var part = new XDocument(new XDeclaration("1.0", "UTF-8", null), root);
        var frame = new XElement(OdfNamespaces.Draw + "frame",
            new XAttribute(OdfNamespaces.Draw + "name", chartName),
            new XAttribute(OdfNamespaces.Svg + "x", OdfLength.From(bounds.Left).ToString()),
            new XAttribute(OdfNamespaces.Svg + "y", OdfLength.From(bounds.Top).ToString()),
            new XAttribute(OdfNamespaces.Svg + "width", OdfLength.From(bounds.Width).ToString()),
            new XAttribute(OdfNamespaces.Svg + "height", OdfLength.From(bounds.Height).ToString()),
            new XElement(OdfNamespaces.Draw + "object",
                new XAttribute(OdfNamespaces.XLink + "href", directory),
                new XAttribute(OdfNamespaces.XLink + "type", "simple"),
                new XAttribute(OdfNamespaces.XLink + "show", "embed"),
                new XAttribute(OdfNamespaces.XLink + "actuate", "onLoad")));
        _document.Package.AddOrReplaceEntry(directory, Array.Empty<byte>(), "application/vnd.oasis.opendocument.chart");
        _document.Package.AddOrReplaceEntry(directory + "content.xml", OdfXmlCodec.Save(part), "text/xml");
        if (hatchDefinitions.Count > 0) {
            var stylesRoot = new XElement(OdfNamespaces.Office + "document-styles",
                new XAttribute(OdfNamespaces.Office + "version", _document.Version.ToToken()));
            OdfXmlCodec.AddStandardNamespaces(stylesRoot);
            stylesRoot.Add(new XElement(OdfNamespaces.Office + "styles", hatchDefinitions));
            _document.Package.AddOrReplaceEntry(directory + "styles.xml",
                OdfXmlCodec.Save(new XDocument(new XDeclaration("1.0", "UTF-8", null), stylesRoot)), "text/xml");
        }
        anchor.Element.Add(frame);
        _document.MarkPartDirty("content.xml");
        return OdsChart.TryRead(_document, frame, anchorRow, anchorColumn)
            ?? throw new InvalidDataException("The authored chart could not be read from its ODS package part.");
    }

    private int ValidateChartRange(string address, string parameter, bool singleCell) {
        if (!SpreadsheetRangeReference.TryParse(address, SpreadsheetAddressDialect.OpenDocument,
            out SpreadsheetRangeReference? range) || !range!.Start.IsCell)
            throw new ArgumentException("Chart data requires an ODF cell address or one-dimensional range.", parameter);
        SpreadsheetCellReference start = range.Start;
        SpreadsheetCellReference end = range.End ?? start;
        if (!end.IsCell || string.IsNullOrEmpty(start.SheetName) ||
            (range.End != null && string.IsNullOrEmpty(end.SheetName) &&
                !string.Equals(start.SheetName, Name, StringComparison.Ordinal)) ||
            (end.SheetName != null && !string.Equals(start.SheetName, end.SheetName, StringComparison.Ordinal)) ||
            _document.GetSheet(start.SheetName!) == null ||
            start.Row!.Value > end.Row!.Value || start.Column!.Value > end.Column!.Value ||
            start.Row.Value != end.Row.Value && start.Column.Value != end.Column.Value)
            throw new ArgumentException("Chart data requires one existing sheet and a one-dimensional cell range.", parameter);
        long count = start.Row.Value == end.Row.Value
            ? end.Column.Value - start.Column.Value + 1L : end.Row.Value - start.Row.Value + 1;
        if (count < 1 || count > MaximumChartPoints || singleCell && count != 1)
            throw new ArgumentOutOfRangeException(parameter, "Chart ranges are limited to 32000 cells; labels require one cell.");
        return checked((int)count);
    }

    internal static bool IsSupportedChartType(OfficeChartType type) =>
        type is >= OfficeChartType.ColumnClustered and <= OfficeChartType.Doughnut or OfficeChartType.Stock || IsThreeDimensional(type);

    internal static bool IsThreeDimensional(OfficeChartType type) => type is >= OfficeChartType.Column3DClustered and <= OfficeChartType.Pie3D;

    internal static string GetChartClass(OfficeChartType type) => type switch {
        OfficeChartType.Line or OfficeChartType.LineStacked or OfficeChartType.LineStacked100 or OfficeChartType.Line3D => "chart:line",
        OfficeChartType.Area or OfficeChartType.AreaStacked or OfficeChartType.AreaStacked100
            or OfficeChartType.Area3D or OfficeChartType.Area3DStacked or OfficeChartType.Area3DStacked100 => "chart:area",
        OfficeChartType.Radar => "chart:radar",
        OfficeChartType.Scatter => "chart:scatter",
        OfficeChartType.Pie or OfficeChartType.Pie3D => "chart:circle",
        OfficeChartType.Doughnut => "chart:ring",
        OfficeChartType.Stock => "chart:stock",
        OfficeChartType.Bubble => "chart:bubble",
        _ => "chart:bar"
    };

    /// <summary>Whether the points of a chart have an area of their own. Points of lines show a look only with a symbol.</summary>
    internal static bool TakesPointStyles(OfficeChartType type) => type is (>= OfficeChartType.ColumnClustered and <= OfficeChartType.BarStacked100)
        or (>= OfficeChartType.Column3DClustered and <= OfficeChartType.Bar3DStacked100)
        or OfficeChartType.Pie or OfficeChartType.Pie3D or OfficeChartType.Doughnut;

    /// <summary>Most points of one series, the limit that Excel had for a long time.</summary>
    internal const int MaximumChartPoints = 32000;
}
