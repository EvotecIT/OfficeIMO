using OfficeIMO.Spreadsheet;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdsSheet {
    /// <summary>
    /// Adds a bounded chart linked to existing ODS cells and anchored in this sheet. Native authoring supports flat column, bar, line and
    /// area charts with their stacked and percentage forms, and radar, scatter, pie and doughnut charts; other chart types throw
    /// <see cref="NotSupportedException"/>. A scatter chart takes its X values from <paramref name="categoriesAddress"/>.
    /// </summary>
    public OdsChart AddChart(OfficeChartType type, string categoriesAddress,
        IReadOnlyList<OdsChartSeries> series, long anchorRow, long anchorColumn,
        OfficeRect bounds, string? title = null, string? name = null) {
        if (!IsSupportedChartType(type)) throw new NotSupportedException($"ODS chart authoring does not support {type} charts.");
        ArgumentOutOfRangeException.ThrowIfNegative(anchorRow);
        ArgumentOutOfRangeException.ThrowIfNegative(anchorColumn);
        if (series == null || series.Count < 1 || series.Count > OdsChart.MaximumSeries)
            throw new ArgumentException("A chart requires one to 256 series.", nameof(series));
        if (type == OfficeChartType.Pie && series.Count != 1)
            throw new ArgumentException("A pie chart requires one series.", nameof(series));
        int pointCount = ValidateChartRange(categoriesAddress, nameof(categoriesAddress), singleCell: false);
        foreach (OdsChartSeries item in series) {
            if (item == null) throw new ArgumentException("Chart series cannot be null.", nameof(series));
            if (ValidateChartRange(item.ValuesAddress, nameof(series), singleCell: false) != pointCount)
                throw new ArgumentException("Each chart series must match the category count.", nameof(series));
            if (item.LabelAddress != null) ValidateChartRange(item.LabelAddress, nameof(series), singleCell: true);
            if (item.PointStyles != null && item.PointStyles.Count != pointCount)
                throw new ArgumentException("Point-style count must match the category count.", nameof(series));
            if (!TakesPointStyles(type) && item.PointStyles?.Any(OdsChartPointStyles.HasAppearanceOverride) == true)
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
        string chartClass = type switch {
            OfficeChartType.Line or OfficeChartType.LineStacked or OfficeChartType.LineStacked100 => "chart:line",
            OfficeChartType.Area or OfficeChartType.AreaStacked or OfficeChartType.AreaStacked100 => "chart:area",
            OfficeChartType.Radar => "chart:radar",
            OfficeChartType.Scatter => "chart:scatter",
            OfficeChartType.Pie => "chart:circle",
            OfficeChartType.Doughnut => "chart:ring",
            _ => "chart:bar"
        };
        string chartName = string.IsNullOrWhiteSpace(name) ? "Chart " + (ordinal - 1).ToString(CultureInfo.InvariantCulture) : name!;
        XNamespace chart = OdfNamespaces.Chart;
        XElement plot = new XElement(chart + "plot-area",
            new XElement(chart + "axis", new XAttribute(chart + "dimension", "x"),
                new XAttribute(chart + "name", "primary-x"),
                type == OfficeChartType.Scatter ? null
                    : new XElement(chart + "categories", new XAttribute(OdfNamespaces.Table + "cell-range-address", categoriesAddress))),
            new XElement(chart + "axis", new XAttribute(chart + "dimension", "y"),
                new XAttribute(chart + "name", "primary-y")));
        var pointStyleDefinitions = new List<XElement>();
        var hatchDefinitions = new List<XElement>();
        for (int seriesIndex = 0; seriesIndex < series.Count; seriesIndex++) {
            OdsChartSeries item = series[seriesIndex];
            var output = new XElement(chart + "series",
                new XAttribute(chart + "values-cell-range-address", item.ValuesAddress),
                new XAttribute(chart + "class", type == OfficeChartType.Doughnut ? "chart:circle" : chartClass));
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
                if (seriesIndex == 0) output.Add(new XElement(chart + "domain", new XAttribute(OdfNamespaces.Table + "cell-range-address", categoriesAddress)));
                string seriesStyleName = "ChartSeries" + seriesIndex.ToString(CultureInfo.InvariantCulture);
                output.SetAttributeValue(chart + "style-name", seriesStyleName);
                pointStyleDefinitions.Add(new XElement(OdfNamespaces.Style + "style",
                    new XAttribute(OdfNamespaces.Style + "name", seriesStyleName),
                    new XAttribute(OdfNamespaces.Style + "family", "chart"),
                    new XElement(OdfNamespaces.Style + "chart-properties", new XAttribute(chart + "symbol-type", item.ShowsSymbols ? "automatic" : "none")),
                    item.ConnectsPoints ? null : new XElement(OdfNamespaces.Style + "graphic-properties", new XAttribute(OdfNamespaces.Draw + "stroke", "none"))));
            }
            if (type is not (OfficeChartType.Pie or OfficeChartType.Doughnut))
                output.SetAttributeValue(chart + "attached-axis", "primary-y");
            if (item.LabelAddress != null)
                output.SetAttributeValue(chart + "label-cell-address", item.LabelAddress);
            OdsChartPointStyles.Write(item.PointStyles, pointCount, seriesIndex,
                output, pointStyleDefinitions, hatchDefinitions);
            plot.Add(output);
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
        var properties = new XElement(OdfNamespaces.Style + "chart-properties",
            new XAttribute(chart + "stacked", type is OfficeChartType.ColumnStacked or OfficeChartType.BarStacked
                or OfficeChartType.LineStacked or OfficeChartType.AreaStacked ? "true" : "false"),
            new XAttribute(chart + "percentage", type is OfficeChartType.ColumnStacked100 or OfficeChartType.BarStacked100
                or OfficeChartType.LineStacked100 or OfficeChartType.AreaStacked100 ? "true" : "false"),
            new XAttribute(chart + "three-dimensional", "false"));
        if (chartClass == "chart:bar")
            properties.SetAttributeValue(chart + "vertical", type is OfficeChartType.BarClustered or OfficeChartType.BarStacked
                or OfficeChartType.BarStacked100 ? "true" : "false");
        root.Add(new XElement(OdfNamespaces.Office + "automatic-styles",
            new XElement(OdfNamespaces.Style + "style",
                new XAttribute(OdfNamespaces.Style + "name", "ChartStyle"),
                new XAttribute(OdfNamespaces.Style + "family", "chart"), properties,
                new XElement(OdfNamespaces.Style + "graphic-properties",
                    new XAttribute(OdfNamespaces.Draw + "fill", "solid"),
                    new XAttribute(OdfNamespaces.Draw + "fill-color", "#FFFFFF"),
                    new XAttribute(OdfNamespaces.Draw + "stroke", "none"))),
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

    internal static bool IsSupportedChartType(OfficeChartType type) => type is >= OfficeChartType.ColumnClustered and <= OfficeChartType.Doughnut;

    /// <summary>Whether the points of a chart have an area of their own. Points of lines show a look only with a symbol.</summary>
    internal static bool TakesPointStyles(OfficeChartType type) => type is (>= OfficeChartType.ColumnClustered and <= OfficeChartType.BarStacked100)
        or OfficeChartType.Pie or OfficeChartType.Doughnut;

    /// <summary>Most points of one series, the limit that Excel had for a long time.</summary>
    internal const int MaximumChartPoints = 32000;
}
