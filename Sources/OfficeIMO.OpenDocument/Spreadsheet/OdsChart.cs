using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

/// <summary>One embedded ODS chart and its source-cell references. Unsupported styling remains preserved package XML.</summary>
public sealed class OdsChart {
    internal const int MaximumSeries = 256;
    private OdsChart(string name, string chartClass, string? title, string? titleCellRangeAddress,
        string? categoriesAddress,
        IReadOnlyList<OdsChartSeries> series, bool isStacked, bool isPercentage, bool isThreeDimensional,
        bool? verticalBars, OfficeRect bounds, long? anchorRow, long? anchorColumn) {
        Name = name;
        ChartClass = chartClass;
        Title = title;
        TitleCellRangeAddress = titleCellRangeAddress;
        CategoriesAddress = categoriesAddress;
        Series = series;
        IsStacked = isStacked;
        IsPercentage = isPercentage;
        IsThreeDimensional = isThreeDimensional;
        VerticalBars = verticalBars;
        Bounds = bounds;
        AnchorRow = anchorRow;
        AnchorColumn = anchorColumn;
    }

    /// <summary>Drawing name in the parent worksheet.</summary>
    public string Name { get; }
    /// <summary>ODF chart class, such as <c>chart:bar</c> or <c>chart:line</c>.</summary>
    public string ChartClass { get; }
    /// <summary>Chart title text when present.</summary>
    public string? Title { get; }
    /// <summary>Cell range supplying the title when the chart uses a referenced title.</summary>
    public string? TitleCellRangeAddress { get; }
    /// <summary>ODF category-cell range referenced by the chart.</summary>
    public string? CategoriesAddress { get; }
    /// <summary>Value ranges and optional label cells in chart order.</summary>
    public IReadOnlyList<OdsChartSeries> Series { get; }
    /// <summary>Whether the plot style requests stacked series.</summary>
    public bool IsStacked { get; }
    /// <summary>Whether the plot style requests percentage stacking.</summary>
    public bool IsPercentage { get; }
    /// <summary>Whether the plot style requests a three-dimensional chart.</summary>
    public bool IsThreeDimensional { get; }
    /// <summary>Whether the series of a three-dimensional chart stand behind each other.</summary>
    internal bool IsDeep { get; private set; }
    /// <summary>The shape of three-dimensional bars, such as <c>cylinder</c>, when the plot style names one.</summary>
    internal string? SolidType { get; private set; }
    /// <summary>What the plot style says about empty value cells: <c>ignore</c>, <c>leave-gap</c> or <c>use-zero</c>.</summary>
    internal string? EmptyCells { get; private set; }
    /// <summary>Whether bars instead of ticks show the opening and closing values of a stock chart.</summary>
    internal bool HasCandleSticks { get; private set; }
    /// <summary>Where the first slice starts, in degrees against the clock from the right, when the plot style says so.</summary>
    internal double? AngleOffset { get; private set; }
    /// <summary>The hole of a doughnut as a percentage of its diameter, when the plot style says so.</summary>
    internal double? HolePercent { get; private set; }
    /// <summary>For bar charts, true means horizontal bars; false means vertical columns.</summary>
    public bool? VerticalBars { get; }
    /// <summary>Frame position and size in the parent worksheet.</summary>
    public OfficeRect Bounds { get; }
    /// <summary>Zero-based row containing the chart frame, or null for a sheet-level shape.</summary>
    public long? AnchorRow { get; }
    /// <summary>Zero-based column containing the chart frame, or null for a sheet-level shape.</summary>
    public long? AnchorColumn { get; }

    internal static OdsChart? TryRead(OdsDocument document, XElement frame, long? anchorRow, long? anchorColumn) {
        if (!TryGetContentPath(frame, out string directory, out string partPath)) return null;
        if (!document.Package.ContainsEntry(partPath)) return null;
        try {
            XDocument part = document.Package.GetXml(partPath);
            XNamespace chart = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
            XElement? chartElement = part.Root?.Element(OdfNamespaces.Office + "body")?
                .Element(OdfNamespaces.Office + "chart")?.Element(chart + "chart");
            XElement[] plots = chartElement?.Elements(chart + "plot-area").Take(2).ToArray() ?? Array.Empty<XElement>();
            if (chartElement == null || plots.Length != 1) return null;
            XElement plot = plots[0];
            string chartClass = NormalizeChartClass(chartElement,
                (string?)chartElement.Attribute(chart + "class")) ?? string.Empty;
            XElement? titleElement = chartElement.Element(chart + "title");
            string? titleCellRangeAddress = (string?)titleElement?
                .Attribute(OdfNamespaces.Table + "cell-range");
            XElement[] titleParagraphs = titleElement?
                .Elements(OdfNamespaces.Text + "p").ToArray() ?? Array.Empty<XElement>();
            string? title = titleCellRangeAddress != null || titleParagraphs.Length == 0 ? null :
                OdfTextCodec.ReadJoined(titleParagraphs);
            // A series on the second value axis names it. Other axes of a series are the first ones.
            string[] valueAxes = plot.Elements(chart + "axis")
                .Where(axis => (string?)axis.Attribute(chart + "dimension") == "y")
                .Select(axis => (string?)axis.Attribute(chart + "name") ?? string.Empty).Take(2).ToArray();
            string? secondaryAxis = valueAxes.Length == 2 && valueAxes[1].Length > 0 ? valueAxes[1] : null;
            string[] categoryAddresses = plot.Elements(chart + "axis")
                .Select(axis => (string?)axis.Element(chart + "categories")?.Attribute(OdfNamespaces.Table + "cell-range-address"))
                .Where(value => !string.IsNullOrWhiteSpace(value)).Select(value => value!).ToArray();
            string? categories = categoryAddresses.Length == 1 ? categoryAddresses[0] : null;
            // Bound native series before expanding compact repeated point styles.
            XElement[] seriesElements = plot.Elements(chart + "series")
                .Take(MaximumSeries + 1).ToArray();
            if (seriesElements.Length > MaximumSeries) return null;
            XDocument? stylesPart = document.Package.ContainsEntry(directory + "styles.xml")
                ? document.Package.GetXml(directory + "styles.xml") : null;
            Dictionary<string, XElement> chartStyles = IndexChartStyles(part, stylesPart);
            XElement? Style(string? name) => name != null && chartStyles.TryGetValue(name, out XElement? found)
                ? found : null;
            XElement? defaultStyle = FindChartDefaultStyle(part)
                ?? (stylesPart == null ? null : FindChartDefaultStyle(stylesPart));
            IReadOnlyDictionary<string, XElement> hatches = OdsChartPointStyles.IndexHatches(part, stylesPart);
            string? DomainAt(XElement element, int index) => (string?)element.Elements(chart + "domain").ElementAtOrDefault(index)?
                .Attribute(OdfNamespaces.Table + "cell-range-address");
            IReadOnlyList<OdsChartSeries> series = Array.AsReadOnly(seriesElements.Select(element => {
                string? seriesClass = NormalizeChartClass(element,
                    (string?)element.Attribute(chart + "class")) ?? chartClass;
                bool radial = seriesClass is "chart:circle" or "chart:ring";
                bool pointStylesProjected = OdsChartPointStyles.TryRead(element, Style, defaultStyle,
                    hatches, radial, out IReadOnlyList<OfficeChartPointStyle?>? pointStyles);
                bool unprojectedAppearance = !pointStylesProjected ||
                    (radial &&
                     OdsChartPointStyles.HasUnprojectedSeriesPieOffset(element, Style, defaultStyle));
                return new OdsChartSeries(
                    (string?)element.Attribute(chart + "values-cell-range-address") ?? string.Empty,
                    (string?)element.Attribute(chart + "label-cell-address"),
                    seriesClass,
                    pointStyles, unprojectedAppearance,
                    DomainAt(element, 0)) {
                    SecondDomainAddress = DomainAt(element, 1),
                    IsSecondary = secondaryAxis != null && (string?)element.Attribute(chart + "attached-axis") == secondaryAxis
                };
            }).ToArray());
            var allProperties = new List<XElement>();
            bool AddStyleChain(string? name) {
                var visited = new HashSet<string>(StringComparer.Ordinal);
                var effective = new XElement(OdfNamespaces.Style + "chart-properties");
                while (!string.IsNullOrEmpty(name)) {
                    if (!visited.Add(name!) || visited.Count > 32) return false;
                    XElement? current = Style(name);
                    if (current == null || (string?)current.Attribute(OdfNamespaces.Style + "family") != "chart") return false;
                    XElement? properties = current.Element(OdfNamespaces.Style + "chart-properties");
                    if (properties != null) {
                        foreach (XAttribute attribute in properties.Attributes()) {
                            if (effective.Attribute(attribute.Name) == null)
                                effective.SetAttributeValue(attribute.Name, attribute.Value);
                        }
                    }
                    name = (string?)current.Attribute(OdfNamespaces.Style + "parent-style-name");
                }
                XElement? defaults = defaultStyle?.Element(OdfNamespaces.Style + "chart-properties");
                if (defaults != null) {
                    foreach (XAttribute attribute in defaults.Attributes()) {
                        if (effective.Attribute(attribute.Name) == null)
                            effective.SetAttributeValue(attribute.Name, attribute.Value);
                    }
                }
                if (effective.HasAttributes) allProperties.Add(effective);
                return true;
            }
            if (!AddStyleChain((string?)chartElement.Attribute(chart + "style-name"))) return null;
            int chartProperties = allProperties.Count;
            if (!AddStyleChain((string?)plot.Attribute(chart + "style-name"))) return null;
            XElement? plotProperties = allProperties.Count > chartProperties ? allProperties[chartProperties] : null;
            foreach (XElement element in seriesElements) {
                if (!AddStyleChain((string?)element.Attribute(chart + "style-name"))) return null;
            }
            bool UnsafeFlag(string name) => allProperties.Any(element => {
                string? token = (string?)element.Attribute(chart + name);
                return token != null && (!OdfBoolean.TryParseXml(token, out bool value) || value);
            });
            bool stacked = UnsafeFlag("stacked");
            bool percentage = UnsafeFlag("percentage");
            bool threeDimensional = UnsafeFlag("three-dimensional");
            bool? vertical = null;
            foreach (XElement element in allProperties) {
                string? token = (string?)element.Attribute(chart + "vertical");
                if (token == null) continue;
                if (!OdfBoolean.TryParseXml(token, out bool parsed)
                    || (vertical.HasValue && vertical.Value != parsed)) {
                    return null;
                }
                vertical = parsed;
            }
            var template = new OdsChart(string.Empty,
                chartClass, title, titleCellRangeAddress, categories, series, stacked, percentage,
                threeDimensional, vertical, default, null, null) {
                IsDeep = threeDimensional && UnsafeFlag("deep"),
                EmptyCells = (string?)plotProperties?.Attribute(chart + "treat-empty-cells"),
                AngleOffset = OdfGradient.TryReadDegrees((string?)plotProperties?.Attribute(chart + "angle-offset"), out double offset) ? offset : null,
                HolePercent = (string?)plotProperties?.Attribute(chart + "hole-size") is { } hole && hole.Trim().EndsWith("%", StringComparison.Ordinal)
                    && double.TryParse(hole.Trim().TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent)
                    && percent >= 0 && percent <= 100 ? percent : null,
                HasCandleSticks = OdfBoolean.TryParseXml((string?)plotProperties?.Attribute(chart + "japanese-candle-stick") ?? "false", out bool candles) && candles,
                SolidType = allProperties.Select(element => (string?)element.Attribute(chart + "solid-type")).FirstOrDefault(static value => value != null)
            };
            return template.WithFrame(frame, anchorRow, anchorColumn);
        } catch (Exception exception) when (exception is InvalidDataException ||
            exception is OfficeInvalidFileException { Owner: OfficeLimitOwners.OpenDocument } ||
            exception is OfficeLimitExceededException limit && limit.Owner == "opendocument" &&
            limit.LimitName == nameof(OdfTextCodec.MaximumDecodedCharacters)) {
            return null;
        }
    }

    internal static bool TryGetContentPath(XElement frame, out string directory, out string partPath) {
        directory = partPath = string.Empty;
        string? href = (string?)frame.Element(OdfNamespaces.Draw + "object")?
            .Attribute(OdfNamespaces.XLink + "href");
        if (string.IsNullOrWhiteSpace(href) || href!.Contains(":") || href.Contains("..") ||
            href.StartsWith("/", StringComparison.Ordinal)) return false;
        directory = OdfPackagePath.NormalizeHref(href);
        if (directory.Length == 0 || directory.Contains("..") || directory.StartsWith("/", StringComparison.Ordinal)) return false;
        if (!directory.EndsWith("/", StringComparison.Ordinal)) directory += "/";
        partPath = directory + "content.xml";
        return true;
    }

    internal OdsChart WithFrame(XElement frame, long? anchorRow, long? anchorColumn) {
        var bounds = new OfficeRect(
            ReadFrameLength(frame, "x"),
            ReadFrameLength(frame, "y"),
            NonNegative(ReadFrameLength(frame, "width")),
            NonNegative(ReadFrameLength(frame, "height")));
        return new OdsChart((string?)frame.Attribute(OdfNamespaces.Draw + "name") ?? string.Empty,
            ChartClass, Title, TitleCellRangeAddress, CategoriesAddress, Series, IsStacked, IsPercentage,
            IsThreeDimensional, VerticalBars, bounds, anchorRow, anchorColumn) {
            IsDeep = IsDeep, SolidType = SolidType, EmptyCells = EmptyCells, HasCandleSticks = HasCandleSticks,
            AngleOffset = AngleOffset, HolePercent = HolePercent
        };
    }

    private static OfficeLength ReadFrameLength(XElement frame, string name) =>
        OdfLength.ParseOfficeLength((string?)frame.Attribute(OdfNamespaces.Svg + name)).GetValueOrDefault();

    private static OfficeLength NonNegative(OfficeLength length) => length.ToEmus() < 0 ? default : length;

    private static Dictionary<string, XElement> IndexChartStyles(XDocument content, XDocument? styles) {
        var index = new Dictionary<string, XElement>(StringComparer.Ordinal);
        void Add(XDocument part) {
            foreach (XElement definition in part.Root?.Elements()
                .Where(element => element.Name == OdfNamespaces.Office + "automatic-styles"
                    || element.Name == OdfNamespaces.Office + "styles")
                .SelectMany(element => element.Elements(OdfNamespaces.Style + "style"))
                ?? Enumerable.Empty<XElement>()) {
                string? name = (string?)definition.Attribute(OdfNamespaces.Style + "name");
                if ((string?)definition.Attribute(OdfNamespaces.Style + "family") == "chart" &&
                    name != null && !index.ContainsKey(name)) index.Add(name, definition);
            }
        }
        Add(content);
        if (styles != null) Add(styles);
        return index;
    }

    private static XElement? FindChartDefaultStyle(XDocument part) =>
        part.Root?.Elements()
            .Where(element => element.Name == OdfNamespaces.Office + "automatic-styles"
                || element.Name == OdfNamespaces.Office + "styles")
            .SelectMany(element => element.Elements(OdfNamespaces.Style + "default-style"))
            .FirstOrDefault(element => (string?)element.Attribute(OdfNamespaces.Style + "family") == "chart");

    private static string? NormalizeChartClass(XElement owner, string? lexical) {
        if (lexical == null) return null;
        int separator = lexical.IndexOf(':');
        if (separator < 0 && owner.GetDefaultNamespace() == OdfNamespaces.Chart)
            return "chart:" + lexical;
        if (separator <= 0 || separator == lexical.Length - 1 || lexical.IndexOf(':', separator + 1) >= 0)
            return lexical;
        string prefix = lexical.Substring(0, separator);
        return owner.GetNamespaceOfPrefix(prefix) == OdfNamespaces.Chart
            ? "chart:" + lexical.Substring(separator + 1)
            : lexical;
    }
}

/// <summary>Cell references for one embedded ODS chart series.</summary>
public sealed class OdsChartSeries {
    /// <summary>Creates a chart series from an ODF cell range and optional one-cell label address.</summary>
    public OdsChartSeries(string valuesAddress, string? labelAddress = null)
        : this(valuesAddress, labelAddress, null) { }

    internal OdsChartSeries(string valuesAddress, string? labelAddress, string? chartClass,
        IReadOnlyList<OfficeChartPointStyle?>? pointStyles = null, bool hasUnprojectedAppearance = false, string? domainAddress = null) {
        ValuesAddress = valuesAddress;
        LabelAddress = labelAddress;
        ChartClass = chartClass;
        PointStyles = pointStyles == null ? null : Array.AsReadOnly(pointStyles.ToArray());
        HasUnprojectedAppearance = hasUnprojectedAppearance;
        DomainAddress = domainAddress;
    }

    /// <summary>ODF range containing the series values.</summary>
    public string ValuesAddress { get; }
    /// <summary>Optional ODF cell containing the series label.</summary>
    public string? LabelAddress { get; }
    /// <summary>Optional series-specific ODF chart class.</summary>
    public string? ChartClass { get; }
    /// <summary>Supported native per-point fill, hatch, and outline overrides, when present.</summary>
    public IReadOnlyList<OfficeChartPointStyle?>? PointStyles { get; }
    internal bool HasUnprojectedAppearance { get; }
    /// <summary>The X values of a scatter series, or the Y values of a bubble series.</summary>
    internal string? DomainAddress { get; }
    /// <summary>The X values of a bubble series, whose own values are the sizes.</summary>
    internal string? SecondDomainAddress { get; init; }
    /// <summary>Whether a line connects the points of a scatter chart, which has only symbols otherwise.</summary>
    internal bool ConnectsPoints { get; private set; }
    /// <summary>Whether the points of a scatter chart have symbols.</summary>
    internal bool ShowsSymbols { get; private set; } = true;

    /// <summary>The kind of this series in a chart that combines several, or none for the kind of the chart.</summary>
    internal OfficeChartType? Kind { get; private set; }
    /// <summary>Whether the series belongs to the second value axis.</summary>
    internal bool IsSecondary { get; init; }

    internal OdsChartSeries WithLines(bool connectsPoints, bool showsSymbols) =>
        new OdsChartSeries(ValuesAddress, LabelAddress, ChartClass, PointStyles, domainAddress: DomainAddress) {
            SecondDomainAddress = SecondDomainAddress, ConnectsPoints = connectsPoints, ShowsSymbols = showsSymbols, Kind = Kind, IsSecondary = IsSecondary
        };

    internal OdsChartSeries WithKind(OfficeChartType? kind, bool secondary) =>
        new OdsChartSeries(ValuesAddress, LabelAddress, ChartClass, PointStyles, domainAddress: DomainAddress) {
            SecondDomainAddress = SecondDomainAddress, ConnectsPoints = ConnectsPoints, ShowsSymbols = ShowsSymbols, Kind = kind, IsSecondary = secondary
        };

    /// <summary>Returns a series with native per-point appearance overrides.</summary>
    public OdsChartSeries WithPointStyles(IReadOnlyList<OfficeChartPointStyle?>? styles) =>
        new OdsChartSeries(ValuesAddress, LabelAddress, ChartClass, styles, domainAddress: DomainAddress) {
            SecondDomainAddress = SecondDomainAddress, ConnectsPoints = ConnectsPoints, ShowsSymbols = ShowsSymbols, Kind = Kind, IsSecondary = IsSecondary
        };
}
