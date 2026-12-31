using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>
/// Reads Office 2016 charts (<c>cx:chartSpace</c>) that the shared renderer draws. Every type but a map
/// chart is restated as a bar or column chart in the classic schema, so the readers of classic charts resolve its
/// text, colours, axes and labels. The renderer calculates totals, bins, quartiles, tiles and rings from the values.
/// </summary>
/// <remarks>The defaults follow the PowerPoint exports of <c>Waterfall</c>, <c>Office2016</c> and <c>Hierarchy</c> in
/// <c>Sources/OfficeIMO.TestAssets/Documents/Charts</c>.</remarks>
internal static class OfficeOpenXmlChartExReader {
    /// <summary>Marks the restated plot area and holds what the classic schema has no elements for.</summary>
    // Every colour is copied with every variation. The colour parts of Office have fewer than 2000 characters.
    private const int MaximumColorPartCharacters = 8192;
    /// <summary>The most points one chart is read with.</summary>
    internal const int MaximumPoints = 200_000;
    private const string NoteUri = "urn:officeimo:chart:chartex:1";

    private static readonly XNamespace Cx = OfficeOpenXmlChartExWriter.Namespace;
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Cs = OfficeChartXml.ChartStyleUri;
    private static readonly XNamespace Note = NoteUri;

    /// <summary>Whether the shared renderer draws this type of Office 2016 chart.</summary>
    internal static bool IsDrawnType(OfficeXmlNode chartSpace) => chartSpace.Child(OfficeOpenXmlChartExWriter.Namespace, "chart")
        .Child(OfficeOpenXmlChartExWriter.Namespace, "plotArea").Child(OfficeOpenXmlChartExWriter.Namespace, "plotAreaRegion")
        .Child(OfficeOpenXmlChartExWriter.Namespace, "series").Attribute("layoutId") is "waterfall" or "funnel" or "clusteredColumn" or "boxWhisker" or "treemap" or "sunburst";

    private static OfficeChartType? ReadType(List<XElement> series) => series.Count == 0 ? null : series[0].Attribute("layoutId")?.Value switch {
        "waterfall" => OfficeChartType.Waterfall,
        "funnel" => OfficeChartType.Funnel,
        "boxWhisker" => OfficeChartType.BoxWhisker,
        "treemap" => OfficeChartType.Treemap,
        "sunburst" => OfficeChartType.Sunburst,
        "clusteredColumn" => series.Any(IsParetoLine) ? OfficeChartType.Pareto : OfficeChartType.Histogram,
        _ => null
    };

    private static bool IsParetoLine(XElement series) => series.Attribute("layoutId")?.Value == "paretoLine";

    // Whether a chart can be drawn, by the version of its part that was tried.
    private static readonly ConditionalWeakTable<OfficeXmlTree, Tuple<int, bool>> Drawable = new();

    /// <summary>The first choice of an <c>mc:AlternateContent</c> when it holds a chart that can be drawn, or none. Every
    /// other Office 2016 chart keeps its fallback, which in files Office saved is a picture of the chart. A chart of a drawn type whose
    /// fallback is empty is taken in any case, so the reason why it is not drawn is reported.</summary>
    /// <param name="alternate">The alternate content.</param>
    /// <param name="chartSpace">Gives the content of the chart part that an <c>a:graphicData</c> names.</param>
    /// <param name="project">Whether the host can project the chart of an <c>a:graphicData</c>.</param>
    internal static OfficeXmlNode FindDrawnChoice(OfficeXmlNode alternate, Func<OfficeXmlNode, OfficeXmlNode> chartSpace, Func<OfficeXmlNode, bool> project) {
        if (alternate.Tree is not { } tree) return default;
        int first = tree.FindChild(alternate.Node, OfficeXmlNamespaces.MarkupCompatibility, "Choice");
        if (first == OfficeXmlTree.NoNode || !OfficeMarkupCompatibility.SupportsChoice(tree, first,
                uri => uri?.EndsWith("/chartex", StringComparison.Ordinal) == true || OfficeMarkupCompatibility.IsEcma376(uri),
                prefix => prefix.StartsWith("cx", StringComparison.Ordinal) ? OfficeOpenXmlChartExWriter.Namespace : null)) return default;
        var choice = new OfficeXmlNode(tree, first);
        bool drawn = false;
        foreach (OfficeXmlNode data in choice.Descendants(OfficeXmlNamespaces.DrawingML, "graphicData")) {
            if (!data.Child(OfficeOpenXmlChartExWriter.Namespace, "chart").Exists) continue;
            OfficeXmlNode space = chartSpace(data);
            if (!IsDrawnType(space)) return default;
            int fallback = tree.FindChild(alternate.Node, OfficeXmlNamespaces.MarkupCompatibility, "Fallback");
            if (fallback == OfficeXmlTree.NoNode || new OfficeXmlNode(tree, fallback).FirstChild.IsNone) return choice;
            OfficeXmlTree part = space.Tree!;
            if (!Drawable.TryGetValue(part, out Tuple<int, bool>? known) || known.Item1 != part.Version) {
                // The picture is closer to Office than a chart drawn with approximations.
                using (OfficeOpenXmlChartFidelityScope scope = OfficeOpenXmlChartFidelityScope.Enter(OfficeChartFidelity.Strict))
                    known = Tuple.Create(part.Version, project(data) && scope.Approximations.Count == 0);
                Drawable.Remove(part);
                Drawable.GetValue(part, _ => known);
            }
            // The fallback stands for the whole choice, so every chart in it has to be drawn.
            if (!known.Item2) return default;
            drawn = true;
        }
        return drawn ? choice : default;
    }

    /// <summary>The snapshot of a restated chart as the type it is, for callers that read or store its data.</summary>
    /// <param name="snapshot">The snapshot of the restated chart.</param>
    /// <param name="chartSpace">The content of the chart part, whose empty series names the classic readers number.</param>
    /// <param name="cells">Whether the host took the values from cells instead of those stored with the chart.</param>
    internal static OfficeChartSnapshot AsStoredType(OfficeChartSnapshot snapshot, OfficeXmlNode chartSpace, bool cells = false) {
        List<XElement> stored = ShownSeries(Parse(chartSpace), stored: !cells);
        OfficeChartType type = ReadType(stored) ?? snapshot.ChartType;
        IReadOnlyList<OfficeSeries> all = snapshot.Data.Series;
        stored.RemoveAll(IsParetoLine);
        if (type == OfficeChartType.Pareto && all.Count > stored.Count && snapshot.Layout.PlotDetails is { Calculation: { } calculation } details) {
            // The lines come after the columns they are calculated from, so only their look is kept.
            snapshot = snapshot.WithLayout(snapshot.Layout with { PlotDetails = details with { Calculation = calculation with { Lines = all.Skip(stored.Count).ToArray() } } });
            all = all.Take(stored.Count).ToArray();
        }
        return snapshot.WithData(type, new OfficeChartData(snapshot.Data.Categories, all.Select((series, index) =>
            (index < stored.Count && stored[index].Element(Cx + "tx")?.Element(Cx + "txData")?.Element(Cx + "v") is { Value: "" } &&
                !(cells && stored[index].Element(Cx + "tx")!.Element(Cx + "txData")!.Element(Cx + "f") is { Value.Length: > 0 })
                ? series with { Name = string.Empty } : series) with {
                    ChartType = null,
                    Totals = snapshot.Layout.PlotDetails?.Waterfall?.Totals is { } totals && index < totals.Count
                        ? totals[index].Where(point => point >= 0 && point < series.Values.Count).ToArray() : series.Totals
                }).ToArray()));
    }

    /// <summary>The Office 2016 chart of <paramref name="part"/> as a classic chart part to read.</summary>
    /// <param name="part">The part of the Office 2016 chart, for its style, fonts and colour map.</param>
    /// <param name="chartSpace">The content of that part.</param>
    /// <param name="resolve">Gives the cells of a formula, whose values may lie in rows, for a host that reads them itself;
    /// otherwise the values stored with the chart are used.</param>
    /// <param name="resolveNames">Gives the texts of the cells of nested names in the same way, the innermost level first.</param>
    /// <exception cref="NotSupportedException">The chart cannot be drawn.</exception>
    internal static IOfficeChartPart Restate(IOfficeChartPart part, OfficeXmlNode chartSpace, Func<string, bool, string?>? resolve = null,
        Func<string, bool, IReadOnlyList<IReadOnlyList<string>>?>? resolveNames = null) {
        XElement classic = new Restatement(ReadStylePart(part.ChartStyles(1), "The chart style cannot be read; the default text and lines are used."), resolve, resolveNames,
            () => ReadStylePart(part.ChartColors(1), "The colours of the chart cannot be read; the accent colours of the theme are used.", MaximumColorPartCharacters)).Restate(Parse(chartSpace));
        byte[] markup = Encoding.UTF8.GetBytes(classic.ToString(SaveOptions.DisableFormatting));
        OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
        var restated = new RestatedPart(part, new OfficeXmlNode(tree, tree.Root));
        OfficeOpenXmlChartTextReader.AttachChartPart(tree, restated);
        return restated;
    }

    /// <summary>The totals and colours noted in a restated plot area; null for any other chart.</summary>
    internal static OfficeChartWaterfall? ReadWaterfall(OfficeXmlNode plot, OfficeXmlNode scheme) {
        List<OfficeXmlNode> entries = ReadNotes(plot);
        if (!entries.Exists(entry => entry.LocalName == "totals")) return null;
        return new OfficeChartWaterfall(
            entries.Where(entry => entry.LocalName == "totals").Select(entry => (IReadOnlyCollection<int>)new HashSet<int>(
                entry.Children().ToList().Select(index => index.IntVal() ?? -1))).ToArray(),
            entries.Where(entry => entry.LocalName == "look").Select(look => OfficeOpenXmlChartPointStyles.ReadStyle(look, scheme) ?? new OfficeChartPointStyle()).ToArray(),
            entries.Where(entry => entry.LocalName == "totals").Select(entry => entry.Attribute("lines") != "0").ToArray());
    }

    /// <summary>What the renderer calculates for a restated plot area; null for any other chart.</summary>
    internal static OfficeChartCalculation? ReadCalculation(OfficeXmlNode plot, OfficeXmlNode scheme) {
        List<OfficeXmlNode> entries = ReadNotes(plot);
        OfficeXmlNode kind = entries.Find(entry => entry.LocalName == "calculation");
        if (kind.IsNone || !Enum.TryParse(kind.Attribute("type"), out OfficeChartType type)) return null;
        OfficeXmlNode bins = entries.Find(entry => entry.LocalName == "bins");
        double? Number(string name) => bins.Attribute(name) is string text ? double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture) : null;
        return new OfficeChartCalculation(type) {
            Unnamed = kind.Attribute("unnamed") == "1",
            Names = entries.Where(entry => entry.LocalName == "names").ToDictionary(names => names.IntAttr("idx") ?? 0, names => new OfficeChartSeriesNames(
                OfficeOpenXmlChartCacheReader.ReadCachedStrings(names.FirstChild, MaximumPoints), OfficeOpenXmlChartCategoryDetails.ReadLevels(default, names.FirstChild))),
            Hierarchies = type is OfficeChartType.Treemap or OfficeChartType.Sunburst ? ReadHierarchies(plot, entries, scheme) : null,
            BoxLines = entries.Where(entry => entry.LocalName == "look").Select(look => OfficeOpenXmlChartPointStyles.ReadStyle(look, scheme) ?? new OfficeChartPointStyle()).ToArray(),
            Binning = bins.IsNone ? null : new OfficeChartBinning(Number("width"), (int?)Number("count"), bins.Attribute("left") == "1", Number("underflow"), Number("overflow")),
            Boxes = entries.Where(entry => entry.LocalName == "box").Select(box => new OfficeChartBoxSettings(box.Attribute("inclusive") == "1",
                box.Attribute("meanLine") == "1", box.Attribute("meanMarker") == "1", box.Attribute("nonoutliers") == "1", box.Attribute("outliers") == "1")).ToArray()
        };
    }

    private static OfficeChartHierarchyLook[] ReadHierarchies(OfficeXmlNode plot, List<OfficeXmlNode> entries, OfficeXmlNode scheme) {
        OfficeXmlNode colorMap = OfficeOpenXmlChartTextReader.ChartPartOf(plot.Parent) is { } part ? OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(part) : default;
        OfficeColor? Color(OfficeXmlNode entry) => OfficeOpenXmlThemeColorResolver.ResolveColor(entry.FirstChild, scheme, colorMap: colorMap);
        List<OfficeColor?> colors = entries.Where(entry => entry.LocalName == "color").Select(Color).ToList();
        if (colors.Contains(null)) throw new NotSupportedException("The automatic colours of the chart cannot be resolved.");
        OfficeColor[] shared = colors.Select(color => color!.Value).ToArray();
        return entries.Where(entry => entry.LocalName == "series").Select(series => {
            List<OfficeXmlNode> own = series.Children().ToList();
            return new OfficeChartHierarchyLook(series.Attribute("parents") switch {
                "none" => OfficeChartParentLabels.None, "banner" => OfficeChartParentLabels.Banner, _ => OfficeChartParentLabels.Overlapping
            }, ReadNodeStyles(own, scheme)) {
                Colors = series.Attribute("filled") == "1" ? Array.Empty<OfficeColor>() : shared,
                DarkText = own.Where(entry => entry.LocalName == "dark").Select(Color).FirstOrDefault()
            };
        }).ToArray();
    }

    private static Dictionary<int, OfficeChartPointStyle> ReadNodeStyles(List<OfficeXmlNode> entries, OfficeXmlNode scheme) {
        var styles = new Dictionary<int, OfficeChartPointStyle>();
        foreach (OfficeXmlNode point in entries.Where(entry => entry.LocalName == "point")) {
            OfficeXmlNode look = point.FirstChild;
            if (!OfficeOpenXmlChartPointStyles.IsSupported(look, scheme))
                OfficeOpenXmlChartFidelityScope.Record("Some fills, lines or effects of single names are not drawn as stored.");
            if (point.IntAttr("idx") is int index && OfficeOpenXmlChartPointStyles.ReadStyle(look, scheme) is { } style) styles[index] = style;
        }
        return styles;
    }

    // Only a chart restated here has notes; the same extension in a file means nothing.
    private static List<OfficeXmlNode> ReadNotes(OfficeXmlNode plot) {
        if (OfficeOpenXmlChartTextReader.ChartPartOf(plot.Parent) is not RestatedPart) return new List<OfficeXmlNode>();
        OfficeXmlNode note = plot.Child(OfficeXmlNamespaces.Chart, "extLst").Child(OfficeXmlNamespaces.Chart, "ext");
        return note.Attribute("uri") == NoteUri ? note.Children().ToList() : new List<OfficeXmlNode>();
    }

    // The classic readers leave out a series without values, so it is left out before totals and looks are noted by position.
    private static List<XElement> ShownSeries(XElement space, bool stored) =>
        (space.Element(Cx + "chart")?.Element(Cx + "plotArea")?.Element(Cx + "plotAreaRegion")?.Elements(Cx + "series") ?? Enumerable.Empty<XElement>())
            .Where(series => series.Attribute("hidden")?.Value is not ("1" or "true") &&
                !(stored && Numbers(space, series)?.Element(Cx + "lvl") is { } level && level.Attribute("ptCount")?.Value is null or "0" && !level.Elements(Cx + "pt").Any())).ToList();

    /// <summary>The totals stored with each waterfall series that a snapshot of the chart has.</summary>
    internal static IReadOnlyList<IReadOnlyList<int>> ReadStoredTotals(OfficeXmlNode chartSpace) => ShownSeries(Parse(chartSpace), stored: true)
        .Where(series => series.Attribute("layoutId")?.Value == "waterfall")
        .Select(series => (IReadOnlyList<int>)(series.Element(Cx + "layoutPr")?.Element(Cx + "subtotals")?.Elements(Cx + "idx") ?? Enumerable.Empty<XElement>())
            .Select(item => int.TryParse(item.Attribute("val")?.Value, NumberStyles.None, CultureInfo.InvariantCulture, out int point) ? point : -1)
            .Where(point => point >= 0).ToArray()).ToArray();

    private static XElement? SeriesData(XElement space, XElement series) => space.Element(Cx + "chartData")?.Elements(Cx + "data")
        .FirstOrDefault(item => item.Attribute("id")?.Value == series.Element(Cx + "dataId")?.Attribute("val")?.Value);

    private static XElement? Numbers(XElement space, XElement series) => SeriesData(space, series)?.Elements(Cx + "numDim")
        .FirstOrDefault(item => item.Attribute("type")?.Value is null or "val" or "size");

    private static XElement Parse(OfficeXmlNode node) => Load(new MemoryStream(node.OuterXml(), writable: false), long.MaxValue);

    private static XElement Load(Stream stream, long limit) {
        using (stream)
        using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = limit == long.MaxValue ? 0L : limit
        })) return XElement.Load(reader);
    }

    // Unlike in classic charts, Office takes the text and lines that an Office 2016 chart leaves out from its style part.
    private static XElement? ReadStylePart(IReadOnlyList<Func<Stream>> parts, string notice, int limit = OfficeOpenXmlChartSeriesReader.MaximumChartStyleCharacters) {
        if (parts.FirstOrDefault() is not { } open) return null;
        try {
            return Load(open(), limit);
        } catch (Exception exception) when (exception is XmlException or InvalidDataException or OfficeLimitExceededException) {
            OfficeOpenXmlChartFidelityScope.Record(notice);
            return null;
        }
    }

    /// <summary>How many points a text counts as. A long one counts as several.</summary>
    internal static int CountPoints(string text) => 1 + text.Length / 32;

    /// <summary>Restates one chart in the classic schema.</summary>
    private sealed class Restatement {
        private const string PaleText = "D9D9D9";
        private readonly XElement? _rules;
        private readonly Func<string, bool, string?>? _resolve;
        private readonly Func<string, bool, IReadOnlyList<IReadOnlyList<string>>?>? _resolveNames;
        private readonly Func<XElement?> _colors;
        private const int MaximumLevels = 64;
        private const int MaximumColors = 1000;
        private const int MaximumBins = 2000;
        private int _points;
        private OfficeChartType _type;
        private bool _scripts;
        private bool _counts;
        private bool _paleFill;

        internal Restatement(XElement? rules, Func<string, bool, string?>? resolve, Func<string, bool, IReadOnlyList<IReadOnlyList<string>>?>? resolveNames, Func<XElement?> colors) {
            _rules = rules;
            _resolve = resolve;
            _resolveNames = resolveNames;
            _colors = colors;
        }

        // Charts with tiles or rings for nested names.
        private bool IsHierarchy => _type is OfficeChartType.Treemap or OfficeChartType.Sunburst;

        internal XElement Restate(XElement space) {
            XElement chart = space.Element(Cx + "chart") ?? throw new NotSupportedException("The chart part has no chart.");
            XElement plot = chart.Element(Cx + "plotArea") ?? throw new NotSupportedException("The chart part has no plot area.");
            XElement region = plot.Element(Cx + "plotAreaRegion") ?? throw new NotSupportedException("The chart part has no series.");
            List<XElement> series = ShownSeries(space, stored: _resolve == null);
            // Cells may hold any text.
            _scripts = _resolve != null || space.Descendants().Any(item =>
                (item.Name == Cx + "pt" || item.Name == Cx + "v" || item.Name == A + "t") && OfficeOpenXmlChartTextReader.HasScriptCharacter(item.Value));
            _type = ReadType(series) ?? throw new NotSupportedException("The chart has no series of a type that is drawn.");
            RecordLeftOut(space);
            string own = OfficeOpenXmlChartExWriter.Layout(_type);
            XElement? line = _type == OfficeChartType.Pareto ? series.Find(IsParetoLine) : null;
            List<XElement> data = series.Where(item => line == null || !IsParetoLine(item)).ToList();
            if (data.Count == 0) throw new NotSupportedException("The chart has no series of a type that is drawn.");
            if (data.Any(item => Attribute(item, "layoutId") != own)) throw new NotSupportedException("The chart mixes series of several types.");
            List<XElement> scales = plot.Elements(Cx + "axis").Where(axis => axis.Element(Cx + "valScaling") != null).ToList();
            // A series names its axes; the order of the axes only counts where it does not.
            XElement? Scale(XElement item) => scales.Find(axis => item.Elements(Cx + "axisId").Any(id => Attribute(id, "val") is string named && named == Attribute(axis, "id")));
            XElement? share = line == null ? null : Scale(line);
            XElement? values = Scale(data[0]) ?? scales.Find(axis => axis != share) ?? scales.FirstOrDefault();
            if (line != null && line.Element(Cx + "axisId") == null) share = scales.Find(axis => axis != values);
            if (share == values) share = null;
            XElement? categories = plot.Elements(Cx + "axis").FirstOrDefault(axis => axis.Element(Cx + "catScaling") != null);

            bool waterfall = _type == OfficeChartType.Waterfall, funnel = _type == OfficeChartType.Funnel;
            var bars = new XElement(C + "barChart", Val("barDir", funnel ? "bar" : "col"), Val("grouping", waterfall || funnel ? "stacked" : "clustered"), Val("varyColors", "0"));
            var note = new XElement(C + "ext", new XAttribute("uri", NoteUri));
            XElement? connector = null;
            if (!waterfall) AddCalculation(note, space, data);
            RecordShared(data);
            for (int index = 0; index < data.Count; index++) {
                bars.Add(RestateSeries(space, data[index], index, series.IndexOf(data[index]), out XElement totals));
                if (!waterfall) continue;
                note.Add(totals);
                XElement layout = data[index].Element(Cx + "layoutPr") ?? new XElement(Cx + "layoutPr");
                AddLooks(note, data[index].Element(Cx + "spPr"));
                if (Attribute(layout.Element(Cx + "visibility"), "connectorLines") is "0" or "false") {
                    totals.SetAttributeValue("lines", "0");
                    continue;
                }
                XElement? joined = data[index].Element(Cx + "spPr")?.Element(A + "ln") ?? Look(null, "seriesLine").Element(A + "ln");
                connector ??= joined;
                if (!XNode.DeepEquals(connector, joined))
                    OfficeOpenXmlChartFidelityScope.Record("The connector lines of all series are drawn like those of the first.");
            }
            if (data.Count > 1 && !waterfall && _type != OfficeChartType.BoxWhisker) ShareNames(note, bars.Elements(C + "ser").ToList());
            string gap = Attribute(categories?.Element(Cx + "catScaling"), "gapWidth") ?? "0.5";
            bars.Add(Val("gapWidth", Text((int)Math.Round(Math.Max(0D, Math.Min(5D, Number(gap) ?? 0.5D)) * 100D))), Val("overlap", waterfall || funnel ? "100" : "0"));
            if (connector != null) bars.Add(new XElement(C + "serLines", new XElement(C + "spPr", connector)));
            bars.Add(Val("axId", "1"), Val("axId", "2"));

            XElement? lines = line == null ? null : RestateLines(series, data, region.Elements(Cx + "series").ToList(), bars.Elements(C + "ser").ToList());
            XElement? heading = RestateTitle(chart.Element(Cx + "title"), "title", 1400, "Chart Title");
            return new XElement(C + "chartSpace", new XAttribute(XNamespace.Xmlns + "c", C), new XAttribute(XNamespace.Xmlns + "a", A),
                Rename(space.Element(Cx + "clrMapOvr"), C + "clrMapOvr"),
                new XElement(C + "chart", heading, Val("autoTitleDeleted", heading == null ? "1" : "0"),
                    new XElement(C + "plotArea", new XElement(C + "layout"), bars, lines,
                        RestateAxis(categories, "catAx", "1", "2", funnel ? "l" : "b", "categoryAxis"), RestateAxis(values, "valAx", "2", "1", funnel ? "b" : "l", "valueAxis"),
                        lines == null ? null : RestateAxis(null, "catAx", "3", "4", "b", "categoryAxis"), lines == null ? null : RestateAxis(share, "valAx", "4", "3", "r", "valueAxis"),
                        Rename(region.Element(Cx + "plotSurface")?.Element(Cx + "spPr"), C + "spPr"), new XElement(C + "extLst", note)),
                    RestateLegend(chart.Element(Cx + "legend")), Val("plotVisOnly", _resolve != null ? "1" : "0"), Val("dispBlanksAs", "gap")),
                Rename(space.Element(Cx + "spPr"), C + "spPr"));
        }

        // What a restated element is read for. Extensions, and what only matters to other kinds of charts or to printing, are left alone.
        private static readonly Dictionary<string, string> Restated = new(StringComparer.Ordinal) {
            ["chartSpace"] = "chartData chart spPr clrMapOvr printSettings",
            ["chart"] = "title plotArea legend",
            ["title"] = "pos align overlay tx spPr txPr",
            ["tx"] = "txData rich",
            ["txData"] = "f v",
            ["plotArea"] = "plotAreaRegion axis",
            ["plotAreaRegion"] = "plotSurface series",
            ["plotSurface"] = "spPr",
            ["series"] = "layoutId ownerIdx uniqueId formatIdx tx spPr dataPt dataLabels dataId layoutPr axisId",
            ["dataPt"] = "idx spPr",
            ["dataLabels"] = "pos numFmt spPr txPr visibility separator dataLabel dataLabelHidden",
            ["dataLabel"] = "idx pos numFmt spPr txPr visibility separator",
            ["dataLabelHidden"] = "idx",
            ["visibility"] = "connectorLines meanLine meanMarker nonoutliers outliers seriesName categoryName value",
            ["layoutPr"] = "visibility subtotals binning aggregation statistics parentLabelLayout",
            ["parentLabelLayout"] = "val",
            ["binning"] = "intervalClosed underflow overflow binSize binCount",
            ["binSize"] = "val",
            ["binCount"] = "val",
            ["aggregation"] = "",
            ["statistics"] = "quartileMethod",
            ["axis"] = "id hidden catScaling valScaling title units majorGridlines minorGridlines majorTickMarks minorTickMarks tickLabels numFmt spPr txPr",
            ["catScaling"] = "gapWidth",
            ["valScaling"] = "max min majorUnit minorUnit",
            ["units"] = "unit unitsLabel",
            ["unitsLabel"] = "",
            ["majorGridlines"] = "spPr",
            ["minorGridlines"] = "spPr",
            ["majorTickMarks"] = "type",
            ["minorTickMarks"] = "type",
            ["tickLabels"] = "",
            ["legend"] = "pos align overlay spPr txPr"
        };

        /// <summary>Records every stored setting that the restatement has no place for.</summary>
        private void RecordLeftOut(XElement element) {
            string name = element.Name.LocalName;
            if (element.Name == Cx + "txPr") RecordText(element, runs: true);
            else if (element.Name == Cx + "rich") RecordText(element, runs: false);
            if (element.Name.Namespace != Cx || !Restated.TryGetValue(name, out string? known)) return;
            string[] names = known.Split(' ');
            foreach (XAttribute attribute in element.Attributes())
                if (!attribute.IsNamespaceDeclaration && attribute.Name.Namespace == XNamespace.None && Array.IndexOf(names, attribute.Name.LocalName) < 0)
                    RecordSetting(name, attribute.Name.LocalName);
            foreach (XElement child in element.Elements()) {
                if (child.Name == Cx + "extLst" || child.Name == Cx + "series" && IsOn(child, "hidden")) continue;
                if (child.Name.Namespace != Cx || Array.IndexOf(names, child.Name.LocalName) < 0) RecordSetting(name, child.Name.LocalName);
                else RecordLeftOut(child);
            }
            if (name == "plotArea" && element.Elements(Cx + "axis").Count() > (_type == OfficeChartType.Pareto ? 3 : 2)) OfficeOpenXmlChartFidelityScope.Record("Some axes of the chart are not drawn.");
            if (name == "series" && IsParetoLine(element))
                foreach (string left in new[] { "dataPt", "dataLabels", "layoutPr" })
                    if (element.Element(Cx + left) != null) RecordSetting("paretoLine", left);
            // Their numbers count every value of every box with its quartiles.
            if (_type == OfficeChartType.BoxWhisker && name is "dataLabel" or "dataLabelHidden")
                OfficeOpenXmlChartFidelityScope.Record("Single data labels of box and whisker charts are drawn like the others.");
        }

        // Office names the points of every series like those of the first, and the classic readers take series of one length only.
        private void ShareNames(XElement note, List<XElement> series) {
            XElement? names = series[0].Element(C + "cat");
            int size = names == null ? 0 : names.Descendants(C + "v").Sum(text => CountPoints(text.Value));
            foreach (XElement item in series.Skip(1)) {
                XElement? own = item.Element(C + "cat");
                own?.Remove();
                // Equal names are added up and nested ones are grouped in every series on its own.
                if (own != null && !_counts && _type != OfficeChartType.Funnel && !XNode.DeepEquals(own, names)) {
                    if (own.Descendants(C + "f").Any()) OfficeOpenXmlChartFidelityScope.Record("All series of the chart are drawn with the names of the first.");
                    else note.Add(new XElement(Note + "names", new XAttribute("idx", Text(series.IndexOf(item))), new XElement(own)));
                }
                if (names == null) continue;
                if ((_points += size) > MaximumPoints) throw new NotSupportedException("The chart has too many values.");
                item.Element(C + "val")!.AddBeforeSelf(new XElement(names));
            }
            List<XElement> counts = series.Elements().Where(item => item.Name == C + "cat" || item.Name == C + "val").Descendants(C + "ptCount").ToList();
            int longest = counts.Select(count => Int(Attribute(count, "val")) ?? 0).DefaultIfEmpty(0).Max();
            foreach (XElement count in counts) count.SetAttributeValue("val", Text(longest));
        }

        // The columns of all series are drawn with the bins of the first.
        private void RecordShared(List<XElement> series) {
            if (series.Count < 2 || _type is not (OfficeChartType.Histogram or OfficeChartType.Pareto)) return;
            string? Bins(XElement item) => item.Element(Cx + "layoutPr")?.Element(Cx + "binning")?.ToString(SaveOptions.DisableFormatting);
            string? bins = Bins(series[0]);
            if (series.Any(item => Bins(item) != bins))
                OfficeOpenXmlChartFidelityScope.Record("All series of the chart are drawn with the bin settings of the first.");
        }

        private static void RecordSetting(string owner, string name) =>
            OfficeOpenXmlChartFidelityScope.Record("The stored '" + name + "' of '" + owner + "' is not drawn.");

        // TextProperties takes size, weight, slant, underline, fill, typeface and rotation. The classic reader judges the runs of titles.
        private void RecordText(XElement text, bool runs) {
            foreach (XAttribute item in text.Element(A + "bodyPr")?.Attributes() ?? Enumerable.Empty<XAttribute>())
                if (!(item.Name.LocalName is "rot" or "vert" or "spcFirstLastPara" or "vertOverflow" or "horzOverflow" or "anchorCtr" or "lIns" or "tIns" or "rIns" or "bIns" ||
                    item.Name.LocalName == "wrap" && item.Value is "square" or "none" || item.Name.LocalName == "anchor" && item.Value == "ctr")) RecordSetting("bodyPr", item.Name.LocalName);
            if (text.Element(A + "bodyPr")?.Elements().FirstOrDefault(item => item.Name.LocalName is not ("noAutofit" or "spAutoFit") && !(item.Name.LocalName == "normAutofit" && !item.HasAttributes)) is { } body)
                RecordSetting("bodyPr", body.Name.LocalName);
            if (text.Element(A + "lstStyle")?.HasElements == true) RecordSetting(text.Name.LocalName, "lstStyle");
            if (runs && text.Elements(A + "p").Skip(1).Any()) RecordSetting("txPr", "p");
            foreach (XElement properties in runs ? text.Elements(A + "p").Elements(A + "pPr") : Enumerable.Empty<XElement>()) {
                foreach (XAttribute item in properties.Attributes())
                    if (!(item.Name.LocalName == "algn" && item.Value == "ctr" || item.Name.LocalName is "rtl" or "lvl" && item.Value == "0")) RecordSetting("pPr", item.Name.LocalName);
                foreach (XElement item in properties.Elements())
                    if (item.Name != A + "defRPr") RecordSetting("pPr", item.Name.LocalName);
            }
            foreach (XElement run in text.Descendants().Where(item => item.Name.Namespace == A && (item.Name.LocalName == "defRPr" || runs && item.Name.LocalName is "rPr" or "endParaRPr"))) {
                foreach (XAttribute item in run.Attributes())
                    if (!(item.Name.LocalName is "sz" or "b" or "i" or "u" or "lang" or "altLang" or "dirty" or "err" or "smtClean" or "smtId" or "noProof" or "kumimoji" or "kern" ||
                        item.Value is "0" or "none" or "noStrike")) RecordSetting("text", item.Name.LocalName);
                foreach (XElement item in run.Elements().Where(item => item.Name == A + "ea" || item.Name == A + "cs"))
                    if (_scripts && Attribute(item, "typeface") is { Length: > 0 } font &&
                        !OfficeOpenXmlChartTextReader.IsSameTypeface(Attribute(run.Element(A + "latin"), "typeface") ?? "+mn-lt", font))
                        OfficeOpenXmlChartFidelityScope.Record("Text in other scripts is drawn with the font for Latin text.");
                foreach (XElement item in run.Elements())
                    if (!(IsFill(item) || item.Name.LocalName is "latin" or "ea" or "cs" or "sym" || item.Name == A + "ln" && item.Element(A + "noFill") != null ||
                        item.Name == A + "effectLst" && !item.HasElements ||
                        item.Name.LocalName is "uLnTx" or "uFillTx" or "uLn" or "uFill" && Attribute(run, "u") is null or "none")) RecordSetting("text", item.Name.LocalName);
            }
        }

        // A stored series fill colours every kind of column; an outline alone keeps their colours.
        private void AddLooks(XElement note, XElement? look) {
            for (int kind = 1; kind <= 3; kind++) {
                XElement style = Rename(WithOutline(look, "dataPoint", kind - 1), Note + "look") ?? new XElement(Note + "look");
                if (!style.Elements().Any(IsFill)) style.AddFirst(new XElement(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", "accent" + Text(kind)))));
                note.Add(style);
            }
        }

        // The place among all series, also the lines of a Pareto chart, decides the automatic colour.
        private XElement RestateSeries(XElement space, XElement series, int index, int place, out XElement totals) {
            XElement data = SeriesData(space, series) ?? throw new NotSupportedException("A series of the chart has no data.");
            XElement numbers = Numbers(space, series) ?? throw new NotSupportedException("A series of the chart has no values.");
            var result = new XElement(C + "ser", Val("idx", Text(place)), Val("order", Text(index)));
            XElement? title = series.Element(Cx + "tx")?.Element(Cx + "txData");
            string? name = title?.Element(Cx + "v")?.Value;
            // Other programs often store the cell of a name without its text.
            string? cell = title?.Element(Cx + "f") is { Value.Length: > 0 } formula ? _resolve?.Invoke(formula.Value, false) : null;
            if (name != null || cell != null)
                result.Add(new XElement(C + "tx", cell == null ? new XElement(C + "v", name)
                    : new XElement(C + "strRef", new XElement(C + "f", cell), name == null ? null : new XElement(C + "strCache", Val("ptCount", "1"), Point(0, name)))));
            // The outline of a waterfall is also that of its connector lines, so its columns note theirs.
            result.Add(_type == OfficeChartType.Waterfall ? Rename(series.Element(Cx + "spPr"), C + "spPr") : WithOutline(series.Element(Cx + "spPr"), "dataPoint", place), Val("invertIfNegative", "0"));
            if (_type != OfficeChartType.BoxWhisker && !IsHierarchy) foreach (XElement point in series.Elements(Cx + "dataPt"))
                if (Index(point) is int position && point.Element(Cx + "spPr") is { } look)
                    result.Add(new XElement(C + "dPt", Val("idx", Text(position)), Val("invertIfNegative", "0"), Rename(look, C + "spPr")));
            // Office leaves the text over a pale fill dark.
            _paleFill = _type != OfficeChartType.Waterfall && Attribute(series.Element(Cx + "spPr")?.Element(A + "solidFill")?.Element(A + "srgbClr"), "val") is { Length: 6 } fill &&
                int.TryParse(fill, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int color) && 299 * (color >> 16) + 587 * (color >> 8 & 255) + 114 * (color & 255) > 150_000;
            result.Add(RestateLabels(series.Element(Cx + "dataLabels")));
            if (data.Element(Cx + "strDim") is { } names) {
                XElement? nested = IsHierarchy ? NestedNames(names) : null;
                if (!IsHierarchy && names.Elements(Cx + "lvl").Skip(1).Any())
                    OfficeOpenXmlChartFidelityScope.Record("Only the inner names of the nested categories are drawn.");
                if ((nested ?? Source(names, "str")) is { } source) result.Add(new XElement(C + "cat", source));
            } else if (data.Elements(Cx + "numDim").FirstOrDefault(item => Attribute(item, "type") == "cat") is { } dates && Source(dates, "num") is { } source) {
                result.Add(new XElement(C + "cat", source));
            }
            result.Add(new XElement(C + "val", Source(numbers, "num") ?? throw new NotSupportedException("The chart holds no copy of its values.")));
            totals = new XElement(Note + "totals", (series.Element(Cx + "layoutPr")?.Element(Cx + "subtotals")?.Elements(Cx + "idx") ?? Enumerable.Empty<XElement>())
                .Select(item => Int(Attribute(item, "val"))).Where(position => position != null).Select(position => new XElement(Note + "idx", new XAttribute("val", Text(position!.Value)))));
            return result;
        }

        // The names of all levels, or null for a single one.
        private XElement? NestedNames(XElement dimension) {
            XElement? formula = dimension.Element(Cx + "f");
            IReadOnlyList<IReadOnlyList<string>>? cells = formula is { Value.Length: > 0 } ? _resolveNames?.Invoke(formula.Value, Attribute(formula, "dir") == "row") : null;
            List<XElement> stored = dimension.Elements(Cx + "lvl").Take(MaximumLevels + 1).ToList();
            if ((cells?.Count ?? stored.Count) > MaximumLevels) throw new NotSupportedException("The chart has too many levels of names.");
            var levels = new List<XElement>();
            // A level without any name has no place in the chart.
            foreach (XElement level in cells != null
                ? cells.Select(texts => new XElement(C + "lvl", texts.Select((text, index) => string.IsNullOrWhiteSpace(text) ? null : Named(index, text))))
                : stored.Select(level => new XElement(C + "lvl", level.Elements(Cx + "pt").Select(point => Index(point) is int index && !string.IsNullOrWhiteSpace(point.Value) ? Named(index, point.Value) : null))))
                if (level.HasElements) levels.Add(level);
            if (levels.Count == 0 || cells == null && stored.Count < 2 || cells?.Count < 2) return null;
            int count = cells != null ? cells.Max(texts => texts.Count) : stored.Max(level => Int(Attribute(level, "ptCount")) ?? 0);
            return new XElement(C + "multiLvlStrRef", new XElement(C + "multiLvlStrCache", Val("ptCount", Text(count)), levels));

            XElement Named(int index, string text) {
                if ((_points += CountPoints(text)) > MaximumPoints) throw new NotSupportedException("The chart has too many values.");
                return Point(index, text);
            }
        }

        // The cells of a dimension, or the values stored for them.
        private XElement? Source(XElement dimension, string kind) {
            XElement? formula = dimension.Element(Cx + "f");
            string? cells = formula is { Value.Length: > 0 } ? _resolve?.Invoke(formula.Value, Attribute(formula, "dir") == "row") : null;
            if (cells != null) return new XElement(C + (kind + "Ref"), new XElement(C + "f", cells));
            if (dimension.Element(Cx + "lvl") is not { } level) return null;
            // Several series can name the same stored values, each of which is copied.
            foreach (XElement point in level.Elements(Cx + "pt"))
                if ((_points += CountPoints(point.Value)) > MaximumPoints) throw new NotSupportedException("The chart has too many values.");
            string? format = Attribute(level, "formatCode");
            return new XElement(C + (kind + "Ref"), new XElement(C + (kind + "Cache"),
                kind == "num" && !string.IsNullOrEmpty(format) ? new XElement(C + "formatCode", format) : null, Val("ptCount", Attribute(level, "ptCount") ?? "0"),
                // An empty point of an unnamed or missing cell has no text.
                level.Elements(Cx + "pt").Where(point => Index(point) != null && point.Value.Length > 0).Select(point => Point(Index(point)!.Value, point.Value))));
        }

        private static XElement Point(int index, string text) => new(C + "pt", new XAttribute("idx", Text(index)), new XElement(C + "v", text));

        private XElement? RestateLabels(XElement? labels) {
            if (labels == null) return null;
            var result = new XElement(C + "dLbls");
            if (_type == OfficeChartType.BoxWhisker) {
                result.Add(LabelSettings(labels, null));
                return result;
            }
            foreach (XElement hidden in labels.Elements(Cx + "dataLabelHidden"))
                if (Index(hidden) is int position)
                    result.Add(new XElement(C + "dLbl", Val("idx", Text(position)), Val("delete", "1")));
            foreach (XElement own in labels.Elements(Cx + "dataLabel"))
                if (Index(own) is int position)
                    result.Add(new XElement(C + "dLbl", Val("idx", Text(position)), LabelSettings(own, labels)));
            result.Add(LabelSettings(labels, null));
            return result;
        }

        // A single label takes what it leaves out from the labels of its series.
        private IEnumerable<XElement?> LabelSettings(XElement label, XElement? parent) {
            XElement? Part(string name) => label.Element(Cx + name) ?? parent?.Element(Cx + name);
            // Office keeps the labels of a funnel in the middle whatever place is stored, and those of tiles and rings at their own places.
            string position = _type == OfficeChartType.Funnel || IsHierarchy ? "ctr" : Attribute(label, "pos") ?? Attribute(parent, "pos") ?? "outEnd";
            bool inside = position is "inEnd" or "ctr" or "inBase";
            // The labels of a box stand beside its lines, in the colour of the others also where they lie on it.
            if (_type == OfficeChartType.BoxWhisker) (position, inside) = (position is "l" or "t" or "b" or "ctr" ? position : "r", false);
            else if (!inside && position != "outEnd") {
                OfficeOpenXmlChartFidelityScope.Record("Data labels are drawn at the end of their columns instead of their stored place.");
                position = "outEnd";
            }
            XElement? visible = Part("visibility");
            yield return Format(Part("numFmt"));
            yield return Rename(Part("spPr"), C + "spPr");
            // Labels over the columns take a colour that can be read there.
            yield return TextProperties(Part("txPr"), "dataLabel", 900, inside && !_paleFill && _type != OfficeChartType.Treemap ? "bg1" : null);
            yield return Val("dLblPos", position);
            yield return Val("showLegendKey", "0");
            yield return Val("showVal", visible == null || IsOn(visible, "value") ? "1" : "0");
            yield return Val("showCatName", IsOn(visible, "categoryName") ? "1" : "0");
            yield return Val("showSerName", IsOn(visible, "seriesName") ? "1" : "0");
            yield return Val("showPercent", "0");
            yield return Val("showBubbleSize", "0");
            yield return new XElement(C + "separator", Part("separator")?.Value ?? ", ");
        }

        private XElement RestateAxis(XElement? axis, string kind, string id, string crossing, string side, string rule) {
            XElement? scaling = axis?.Element(Cx + "valScaling");
            string? Limit(string name) => Number(Attribute(scaling, name)) is double value ? Text(value) : null;
            bool category = kind == "catAx", share = side == "r";
            if (share && scaling != null) {
                // The line ends at the whole, also where the file leaves the limits out.
                if (scaling.Attribute("max") == null) scaling.SetAttributeValue("max", "1");
                if (scaling.Attribute("min") == null) scaling.SetAttributeValue("min", "0");
            }
            // The stages of a funnel run from the top to the bottom.
            var range = new XElement(C + "scaling", Val("orientation", category && _type == OfficeChartType.Funnel ? "maxMin" : "minMax"));
            if (Limit("max") is string maximum) range.Add(Val("max", maximum));
            if (Limit("min") is string minimum) range.Add(Val("min", minimum));
            var result = new XElement(C + kind, Val("axId", id), range, Val("delete", axis == null || IsOn(axis, "hidden") ? "1" : "0"), Val("axPos", side));
            foreach (string lines in new[] { "majorGridlines", "minorGridlines" })
                if (axis?.Element(Cx + lines) is { } stored)
                    result.Add(new XElement(C + lines, Look(stored, lines == "majorGridlines" ? "gridlineMajor" : "gridlineMinor")));
            result.Add(RestateTitle(axis?.Element(Cx + "title"), "axisTitle", 900, "Axis Title"),
                // Shares and counts do not have the format of the values.
                (share || !category && _counts) && (axis?.Element(Cx + "numFmt") == null || IsOn(axis.Element(Cx + "numFmt"), "sourceLinked"))
                    ? new XElement(C + "numFmt", new XAttribute("formatCode", share ? "0%" : "General"), new XAttribute("sourceLinked", "0"))
                    : Format(axis?.Element(Cx + "numFmt")) ?? new XElement(C + "numFmt", new XAttribute("formatCode", "General"), new XAttribute("sourceLinked", "1")),
                Val("majorTickMark", Attribute(axis?.Element(Cx + "majorTickMarks"), "type") ?? "none"),
                Val("minorTickMark", Attribute(axis?.Element(Cx + "minorTickMarks"), "type") ?? "none"),
                Val("tickLblPos", axis?.Element(Cx + "tickLabels") == null ? "none" : share ? "nextTo" : "low"),
                Look(axis, rule), TextProperties(axis?.Element(Cx + "txPr"), rule, 900), Val("crossAx", crossing), Val("crosses", share ? "max" : "autoZero"));
            if (category) return result;
            result.Add(Val("crossBetween", "between"));
            if (Limit("majorUnit") is string major) result.Add(Val("majorUnit", major));
            if (Limit("minorUnit") is string minor) result.Add(Val("minorUnit", minor));
            XElement? units = axis?.Element(Cx + "units");
            if (Attribute(units, "unit") is string unit && unit != "none" && !(share && unit == "percentage")) {
                if (unit == "percentage") OfficeOpenXmlChartFidelityScope.Approximate("The value axis shows percentages of its values.", "The value axis shows its values instead of percentages.");
                else result.Add(new XElement(C + "dispUnits", Val("builtInUnit", unit), units!.Element(Cx + "unitsLabel") == null ? null : new XElement(C + "dispUnitsLbl")));
            }
            return result;
        }

        /// <summary>Notes what the renderer calculates for a chart that is not drawn from its values as they are.</summary>
        private void AddCalculation(XElement note, XElement space, List<XElement> series) {
            var kind = new XElement(Note + "calculation", new XAttribute("type", _type.ToString()));
            note.Add(kind);
            if (_type == OfficeChartType.BoxWhisker) {
                kind.SetAttributeValue("unnamed", series.Any(item => SeriesData(space, item) is { } data &&
                    (data.Element(Cx + "strDim") != null || data.Elements(Cx + "numDim").Any(numbers => Attribute(numbers, "type") == "cat"))) ? "0" : "1");
                foreach (XElement item in series) {
                    XElement? layout = item.Element(Cx + "layoutPr"), visible = layout?.Element(Cx + "visibility");
                    var box = new XElement(Note + "box", new XAttribute("inclusive", Attribute(layout?.Element(Cx + "statistics"), "quartileMethod") == "inclusive" ? "1" : "0"));
                    foreach (string part in new[] { "meanLine", "meanMarker", "nonoutliers", "outliers" })
                        box.SetAttributeValue(part, (Attribute(visible, part) == null ? part is "meanMarker" or "outliers" : IsOn(visible, part)) ? "1" : "0");
                    note.Add(box);
                    // Without an outline the lines of a box take the colour of their series, also over a fill of its own.
                    XElement lines = StyleLine("dataPointLine") ?? new XElement(A + "ln", new XAttribute("w", "28575"),
                        new XElement(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", "phClr"))));
                    note.Add(new XElement(Note + "look", InSeriesColor(lines, series.IndexOf(item))));
                }
                return;
            }
            if (IsHierarchy) AddHierarchies(note, series);
            if (_type is not (OfficeChartType.Histogram or OfficeChartType.Pareto)) return;
            XElement? properties = series[0].Element(Cx + "layoutPr"), binning = properties?.Element(Cx + "binning");
            if (binning == null && (properties?.Element(Cx + "aggregation") != null || _type == OfficeChartType.Pareto)) return;
            var bins = new XElement(Note + "bins", new XAttribute("left", Attribute(binning, "intervalClosed") == "l" ? "1" : "0"));
            void Add(string name, string? text) {
                if (text != null && Number(text) is not double) OfficeOpenXmlChartFidelityScope.Record("The '" + name + "' of the bins is drawn from the values.");
                else if (text != null) bins.SetAttributeValue(name, Text(Number(text)!.Value));
            }
            // The bin size and count are written as an attribute or as text.
            string? Part(string name) => binning?.Element(Cx + name) is { } part ? Attribute(part, "val") ?? part.Value : null;
            Add("width", Part("binSize"));
            if (Int(Part("binCount")) is int count) {
                bins.SetAttributeValue("count", Text(Math.Max(1, Math.Min(MaximumBins, count))));
                if (count is < 1 or > MaximumBins) OfficeOpenXmlChartFidelityScope.Record("The chart is drawn with another number of bins than the stored one.");
            }
            Add("underflow", Attribute(binning, "underflow"));
            Add("overflow", Attribute(binning, "overflow"));
            note.Add(bins);
            _counts = true;
        }

        // The looks of names, which are counted with their groups, and the colours that the outermost names take in turn.
        private void AddHierarchies(XElement note, List<XElement> series) {
            bool automatic = false;
            foreach (XElement item in series) {
                bool filled = item.Element(Cx + "spPr")?.Elements().Any(IsFill) == true;
                automatic |= !filled;
                var look = new XElement(Note + "series", new XAttribute("filled", filled ? "1" : "0"),
                    new XAttribute("parents", Attribute(item.Element(Cx + "layoutPr")?.Element(Cx + "parentLabelLayout"), "val") ?? "overlapping"));
                foreach (XElement point in item.Elements(Cx + "dataPt"))
                    if (Index(point) is int position && point.Element(Cx + "spPr") is { } own)
                        look.Add(new XElement(Note + "point", new XAttribute("idx", Text(position)), Rename(own, C + "spPr")));
                // Office leaves the text over a pale fill dark unless it has a colour of its own.
                if (_type == OfficeChartType.Sunburst && item.Element(Cx + "dataLabels")?.Element(Cx + "txPr")?.Element(A + "p")?.Descendants().Any(IsFill) != true)
                    look.Add(new XElement(Note + "dark", TextProperties(null, "dataLabel", 900).Descendants().First(IsFill)));
                note.Add(look);
            }
            if (automatic) foreach (XElement color in GroupColors()) note.Add(new XElement(Note + "color", new XElement(A + "solidFill", color)));
        }

        // The colours of the chart's colour part with each of its variations, or those of Office's usual one.
        private IEnumerable<XElement> GroupColors() {
            XElement? stored = _colors();
            if (stored != null && Attribute(stored, "meth") is not (null or "cycle")) {
                OfficeOpenXmlChartFidelityScope.Record("The colours of the chart are drawn as the accent colours of the theme.");
                stored = null;
            }
            List<XElement> colors = stored?.Elements().Where(item => item.Name.Namespace == A).ToList() ?? new List<XElement>();
            if (colors.Count == 0) colors = Enumerable.Range(1, 6).Select(accent => new XElement(A + "schemeClr", new XAttribute("val", "accent" + Text(accent)))).ToList();
            List<XElement> variations = stored?.Elements(Cs + "variation").ToList() ?? new[] { (100, 0), (60, 0), (80, 20), (80, 0), (60, 40), (50, 0), (70, 30), (70, 0), (50, 50) }
                .Select(part => new XElement(Cs + "variation", part.Item1 == 100 ? null : new XElement(A + "lumMod", new XAttribute("val", Text(part.Item1 * 1000))),
                    part.Item2 == 0 ? null : new XElement(A + "lumOff", new XAttribute("val", Text(part.Item2 * 1000))))).ToList();
            if (variations.Count == 0) variations.Add(new XElement(Cs + "variation"));
            return variations.SelectMany(variation => colors.Select(color => new XElement(color.Name, color.Attributes(), color.Elements(), variation.Elements()))).Take(MaximumColors);
        }

        // The cumulative lines of a Pareto chart, one for each series of columns. They have the values of the columns, which the renderer replaces.
        private XElement RestateLines(List<XElement> shown, List<XElement> data, List<XElement> stored, List<XElement> columns) {
            var owned = new Dictionary<XElement, XElement>();
            var others = new Queue<XElement>();
            foreach (XElement line in shown.Where(IsParetoLine)) {
                // A line names the place of its columns among the series.
                XElement? owner = Int(Attribute(line, "ownerIdx")) is int place && place < stored.Count ? stored[place] : null;
                if (owner != null && data.Contains(owner) && !owned.ContainsKey(owner)) owned.Add(owner, line);
                else others.Enqueue(line);
            }
            foreach (XElement item in data)
                if (others.Count > 0 && !owned.ContainsKey(item)) owned.Add(item, others.Dequeue());
            var result = new XElement(C + "lineChart", Val("grouping", "standard"), Val("varyColors", "0"));
            for (int index = 0; index < data.Count; index++) {
                XElement? line = owned.TryGetValue(data[index], out XElement? found) ? found : null;
                int place = line == null ? shown.Count + index : shown.IndexOf(line);
                result.Add(new XElement(C + "ser", Val("idx", Text(place)), Val("order", Text(data.Count + index)),
                    line == null ? new XElement(C + "spPr", new XElement(A + "ln", new XElement(A + "noFill"))) : WithOutline(line.Element(Cx + "spPr"), "dataPointLine", place),
                    new XElement(C + "marker", Val("symbol", "none")), columns[index].Element(C + "cat"), columns[index].Element(C + "val"), Val("smooth", "0")));
            }
            result.Add(Val("marker", "1"), Val("axId", "3"), Val("axId", "4"));
            return result;
        }

        /// <summary>The look of a series with the outline of the chart style where it has none of its own.</summary>
        private XElement? WithOutline(XElement? stored, string rule, int index) {
            if (stored?.Element(A + "ln") != null) return Rename(stored, C + "spPr");
            if (StyleLine(rule) is not { } line) return Rename(stored, C + "spPr");
            line = InSeriesColor(line, index);
            XElement result = stored == null ? new XElement(C + "spPr") : Rename(stored, C + "spPr")!;
            if (result.Elements().LastOrDefault(IsFill) is { } fill) fill.AddAfterSelf(line); else result.AddFirst(line);
            return result;
        }

        private static XElement InSeriesColor(XElement line, int index) {
            line = new XElement(line);
            foreach (XElement color in line.Descendants(A + "schemeClr"))
                if (Attribute(color, "val") == "phClr") color.SetAttributeValue("val", "accent" + Text(index % 6 + 1));
            return line;
        }

        private XElement? StyleLine(string rule) => _rules?.Element(Cs + rule)?.Element(Cs + "spPr")?.Element(A + "ln");

        private XElement? RestateTitle(XElement? title, string rule, int size, string placeholder) {
            if (title == null) return null;
            XElement? stored = title.Element(Cx + "tx");
            XElement? rich = stored?.Element(Cx + "rich");
            XElement? linked = stored?.Element(Cx + "txData");
            string? text = linked?.Element(Cx + "v")?.Value;
            if (text == null && linked?.Element(Cx + "f") != null) throw new NotSupportedException("The chart title is a formula without a cached value.");
            text ??= placeholder;
            string side = rule == "title" ? "t" : title.Parent!.Element(Cx + "valScaling") != null ? "l" : "b";
            if ((Attribute(title, "pos") ?? "t") is var place && place != "t" && place != side || (Attribute(title, "align") ?? "ctr") != "ctr")
                OfficeOpenXmlChartFidelityScope.Record("Titles are drawn centred at their usual side.");
            XElement body = TextProperties(rich ?? title.Element(Cx + "txPr"), rule, size, turned: title.Parent!.Element(Cx + "valScaling") != null);
            XElement properties = body.Element(A + "p")!.Element(A + "pPr")!.Element(A + "defRPr")!;
            body.Name = C + "rich";
            body.Element(A + "p")!.Remove();
            if (rich != null) {
                // The runs keep their own formatting, so the classic reader sees when it differs.
                XElement defaults = TextProperties(null, rule, size).Element(A + "p")!.Element(A + "pPr")!.Element(A + "defRPr")!;
                foreach (XElement line in rich.Elements(A + "p")) body.Add(TitleParagraph(line, defaults));
            } else foreach (string line in text.Split('\n'))
                body.Add(new XElement(A + "p", new XElement(A + "pPr", new XElement(properties)), new XElement(A + "r", Rename(properties, A + "rPr"), new XElement(A + "t", line))));
            return new XElement(C + "title", new XElement(C + "tx", body), Val("overlay", IsOn(title, "overlay") ? "1" : "0"), Rename(title.Element(Cx + "spPr"), C + "spPr"));
        }

        private static XElement TitleParagraph(XElement stored, XElement defaults) {
            var run = new XElement(defaults);
            ApplyText(run, stored.Element(A + "pPr")?.Element(A + "defRPr"));
            var properties = new XElement(stored.Element(A + "pPr") ?? new XElement(A + "pPr"));
            properties.Elements(A + "defRPr").Remove();
            properties.AddFirst(run);
            // Office writes these on every title; they say what a title does anyway.
            properties.Attributes().Where(item => item.Name.LocalName == "algn" && item.Value == "ctr" || item.Name.LocalName == "rtl" && item.Value == "0").Remove();
            var paragraph = new XElement(A + "p", properties, stored.Elements().Where(part => part.Name != A + "pPr" && part.Name != A + "endParaRPr"));
            foreach (XElement own in paragraph.Descendants(A + "rPr")) {
                own.Attributes().Where(item => item.Name.LocalName == "cap" && item.Value == "none" || item.Name.LocalName is "kumimoji" or "normalizeH" && item.Value == "0").Remove();
                own.Elements().Where(part => part.Name == A + "ln" && part.Element(A + "noFill") != null || part.Name == A + "effectLst" && !part.HasElements).Remove();
            }
            return paragraph;
        }

        private XElement? RestateLegend(XElement? legend) {
            if (legend == null) return null;
            if ((Attribute(legend, "align") ?? "ctr") != "ctr") OfficeOpenXmlChartFidelityScope.Record("The legend is drawn at the middle of its side.");
            return new XElement(C + "legend", Val("legendPos", Attribute(legend, "pos") ?? "r"), Val("overlay", IsOn(legend, "overlay") ? "1" : "0"),
                Rename(legend.Element(Cx + "spPr"), C + "spPr"), TextProperties(legend.Element(Cx + "txPr"), "legend", 900));
        }

        // The stored shape properties, or a line from the chart style.
        private XElement Look(XElement? owner, string rule) {
            if (owner?.Element(Cx + "spPr") is { } stored) return Rename(stored, C + "spPr")!;
            XElement? line = _rules?.Element(Cs + rule)?.Element(Cs + "spPr")?.Element(A + "ln");
            return new XElement(C + "spPr", line == null ? Line(PaleText) : new XElement(line));
        }

        // Office keeps the text of a chart element in its paragraph's end or first run as well as in the default run properties.
        private XElement TextProperties(XElement? stored, string rule, int size, string? color = null, bool turned = false) {
            XElement? style = _rules?.Element(Cs + rule);
            XElement run = new(A + "defRPr", new XAttribute("sz", Text(size)), new XAttribute("b", "0"),
                new XElement(A + "solidFill", color != null ? new XElement(A + "schemeClr", new XAttribute("val", color)) : style?.Element(Cs + "fontRef")?.Elements().FirstOrDefault() is { } own ? new XElement(own)
                    : new XElement(A + "schemeClr", new XAttribute("val", "tx1"), new XElement(A + "lumMod", new XAttribute("val", "65000")), new XElement(A + "lumOff", new XAttribute("val", "35000")))),
                Attribute(style?.Element(Cs + "fontRef"), "idx") == "major" ? new XElement(A + "latin", new XAttribute("typeface", "+mj-lt")) : null);
            XElement? paragraph = stored?.Element(A + "p");
            foreach (XElement? layer in new[] { style?.Element(Cs + "defRPr"), paragraph?.Element(A + "pPr")?.Element(A + "defRPr"),
                paragraph?.Element(A + "r")?.Element(A + "rPr") ?? paragraph?.Element(A + "endParaRPr") }) {
                ApplyText(run, layer);
            }
            var body = new XElement(A + "bodyPr");
            string? rotation = Attribute(stored?.Element(A + "bodyPr"), "rot") ?? (turned ? "-5400000" : null);
            if (rotation != null) body.SetAttributeValue("rot", rotation);
            if (Attribute(stored?.Element(A + "bodyPr"), "vert") is string direction) body.SetAttributeValue("vert", direction);
            return new XElement(C + "txPr", body, new XElement(A + "lstStyle"),
                new XElement(A + "p", new XElement(A + "pPr", run), new XElement(A + "endParaRPr", new XAttribute("lang", "en-US"))));
        }

        private static void ApplyText(XElement run, XElement? layer) {
            if (layer == null) return;
            foreach (string attribute in new[] { "sz", "b", "i", "u" })
                if (Attribute(layer, attribute) is string value) run.SetAttributeValue(attribute, value);
            foreach (XElement part in layer.Elements().Where(part => IsFill(part) || part.Name == A + "latin")) {
                if (IsFill(part)) run.Elements().Where(IsFill).Remove();
                else run.Elements(part.Name).Remove();
                if (IsFill(part)) run.AddFirst(new XElement(part)); else run.Add(new XElement(part));
            }
        }

        private static XElement? Format(XElement? format) => format == null ? null : new XElement(C + "numFmt",
            new XAttribute("formatCode", Attribute(format, "formatCode") ?? "General"), new XAttribute("sourceLinked", IsOn(format, "sourceLinked") ? "1" : "0"));

        private static XElement Line(string color) => new(A + "ln", new XAttribute("w", "9525"),
            new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", color))));

        private static bool IsFill(XElement element) => element.Name.Namespace == A && element.Name.LocalName is ("solidFill" or "gradFill" or "pattFill" or "blipFill" or "noFill");

        private static XElement? Rename(XElement? element, XName name) => element == null ? null : new XElement(element) { Name = name };

        private static XElement Val(string name, string value) => new(C + name, new XAttribute("val", value));

        private static string? Attribute(XElement? element, string name) => element?.Attribute(name)?.Value;

        private static bool IsOn(XElement? element, string name) => Attribute(element, name) is "1" or "true";

        private static int? Index(XElement element) => Int(Attribute(element, "idx"));

        private static int? Int(string? text) => int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int value) ? value : null;

        private static double? Number(string? text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) &&
            !double.IsNaN(value) && !double.IsInfinity(value) ? value : null;

        private static string Text(int value) => value.ToString(CultureInfo.InvariantCulture);

        private static string Text(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    }

    /// <summary>The chart part with its restated chart space; styles, fonts and colours stay those of the source.</summary>
    private sealed class RestatedPart : IOfficeChartPart {
        private readonly IOfficeChartPart _source;

        internal RestatedPart(IOfficeChartPart source, OfficeXmlNode chartSpace) {
            _source = source;
            ChartSpace = chartSpace;
        }

        public OfficeXmlNode ChartSpace { get; }
        public IReadOnlyList<Func<Stream>> ChartStyles(int limit) => Array.Empty<Func<Stream>>();
        public IReadOnlyList<Func<Stream>> ChartColors(int limit) => Array.Empty<Func<Stream>>();
        public OfficeXmlNode HostColorMap => _source.HostColorMap;
        public OfficeXmlNode HostFontScheme => _source.HostFontScheme;
        public IReadOnlyList<IOfficeChartEmbeddedPackage> EmbeddedPackages(int limit) => Array.Empty<IOfficeChartEmbeddedPackage>();
        public bool IsExternalRelationship(string? id) => false;
        public Stream? OpenImage(string id) => _source.OpenImage(id);
        public void MarkEdited() => throw new NotSupportedException("A restated chart is only read.");
    }
}
