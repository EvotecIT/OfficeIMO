using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>
/// Reads Office 2016 charts (<c>cx:chartSpace</c>) that the shared renderer draws. A waterfall chart is restated as a stacked
/// column chart in the classic schema, so the readers of classic charts resolve its text, colours, axes and labels.
/// </summary>
/// <remarks>The defaults follow the PowerPoint exports of <c>Sources/OfficeIMO.TestAssets/Documents/Charts/Waterfall</c>.</remarks>
internal static class OfficeOpenXmlChartExReader {
    /// <summary>Marks the restated plot area and holds what the classic schema has no elements for.</summary>
    private const string NoteUri = "urn:officeimo:chart:waterfall:1";

    private static readonly XNamespace Cx = OfficeOpenXmlChartExWriter.Namespace;
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Cs = OfficeChartXml.ChartStyleUri;
    private static readonly XNamespace Note = NoteUri;

    /// <summary>Whether the first series of an Office 2016 chart is a waterfall.</summary>
    internal static bool IsWaterfall(OfficeXmlNode chartSpace) => chartSpace.Child(OfficeOpenXmlChartExWriter.Namespace, "chart")
        .Child(OfficeOpenXmlChartExWriter.Namespace, "plotArea").Child(OfficeOpenXmlChartExWriter.Namespace, "plotAreaRegion")
        .Child(OfficeOpenXmlChartExWriter.Namespace, "series").Attribute("layoutId") == "waterfall";

    /// <summary>The choice of an <c>mc:AlternateContent</c> that holds a waterfall chart with its values, or none. Every other
    /// Office 2016 chart keeps its fallback, which in files Office saved is a picture of the chart.</summary>
    /// <param name="alternate">The alternate content.</param>
    /// <param name="chartSpace">Gives the content of the chart part a relationship id names.</param>
    internal static OfficeXmlNode FindDrawnChoice(OfficeXmlNode alternate, Func<string, OfficeXmlNode> chartSpace) {
        foreach (OfficeXmlNode choice in alternate.Children()) {
            if (choice.Attribute("Requires")?.StartsWith("cx", StringComparison.Ordinal) != true) continue;
            foreach (OfficeXmlNode data in choice.Descendants(OfficeXmlNamespaces.DrawingML, "graphicData")) {
                if (data.Child(OfficeOpenXmlChartExWriter.Namespace, "chart").Attribute(OfficeXmlNamespaces.Relationships, "id") is not { } id) continue;
                OfficeXmlNode space = chartSpace(id);
                if (IsWaterfall(space) && space.Child(OfficeOpenXmlChartExWriter.Namespace, "chartData").Child(OfficeOpenXmlChartExWriter.Namespace, "data")
                    .Child(OfficeOpenXmlChartExWriter.Namespace, "numDim").Child(OfficeOpenXmlChartExWriter.Namespace, "lvl").Exists) return choice;
            }
        }
        return default;
    }

    /// <summary>The waterfall chart of <paramref name="part"/> as a classic chart part to read.</summary>
    /// <param name="part">The part of the Office 2016 chart, for its style, fonts and colour map.</param>
    /// <param name="chartSpace">The content of that part.</param>
    /// <param name="resolve">Gives the cells of a formula, whose values may lie in rows, for a host that reads them itself;
    /// otherwise the values stored with the chart are used.</param>
    /// <exception cref="NotSupportedException">The chart cannot be drawn.</exception>
    internal static IOfficeChartPart Restate(IOfficeChartPart part, OfficeXmlNode chartSpace, Func<string, bool, string?>? resolve = null) {
        XElement classic = new Restatement(ReadStyleRules(part), resolve).Restate(Parse(chartSpace));
        byte[] markup = Encoding.UTF8.GetBytes(classic.ToString(SaveOptions.DisableFormatting));
        OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
        var restated = new RestatedPart(part, new OfficeXmlNode(tree, tree.Root));
        OfficeOpenXmlChartTextReader.AttachChartPart(tree, restated);
        return restated;
    }

    /// <summary>The totals and colours noted in a restated plot area; null for any other chart.</summary>
    internal static OfficeChartWaterfall? ReadNote(OfficeXmlNode plot, OfficeXmlNode scheme) {
        OfficeXmlNode note = plot.Child(OfficeXmlNamespaces.Chart, "extLst").Child(OfficeXmlNamespaces.Chart, "ext");
        if (note.Attribute("uri") != NoteUri) return null;
        List<OfficeXmlNode> entries = note.Children().ToList();
        return new OfficeChartWaterfall(
            entries.Where(entry => entry.LocalName == "totals").Select(entry => (IReadOnlyCollection<int>)new HashSet<int>(
                entry.Children().ToList().Select(index => index.IntVal() ?? -1))).ToArray(),
            entries.Where(entry => entry.LocalName == "look").Select(look => OfficeOpenXmlChartPointStyles.ReadStyle(look, scheme) ?? new OfficeChartPointStyle()).ToArray());
    }

    private static XElement Parse(OfficeXmlNode node) => Load(new MemoryStream(node.OuterXml(), writable: false), long.MaxValue);

    private static XElement Load(Stream stream, long limit) {
        using (stream)
        using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = limit == long.MaxValue ? 0L : limit
        })) return XElement.Load(reader);
    }

    // Unlike in classic charts, Office takes the text and lines that an Office 2016 chart leaves out from its style part.
    private static XElement? ReadStyleRules(IOfficeChartPart part) {
        if (part.ChartStyles(1).FirstOrDefault() is not { } open) return null;
        try {
            return Load(open(), OfficeOpenXmlChartSeriesReader.MaximumChartStyleCharacters);
        } catch (Exception exception) when (exception is XmlException or InvalidDataException) {
            OfficeOpenXmlChartFidelityScope.Record("The chart style cannot be read; the default text and lines are used.");
            return null;
        }
    }

    /// <summary>Restates one waterfall chart in the classic schema.</summary>
    private sealed class Restatement {
        private const string PaleText = "D9D9D9";
        private readonly XElement? _rules;
        private readonly Func<string, bool, string?>? _resolve;

        internal Restatement(XElement? rules, Func<string, bool, string?>? resolve) {
            _rules = rules;
            _resolve = resolve;
        }

        internal XElement Restate(XElement space) {
            XElement chart = space.Element(Cx + "chart") ?? throw new NotSupportedException("The chart part has no chart.");
            XElement plot = chart.Element(Cx + "plotArea") ?? throw new NotSupportedException("The chart part has no plot area.");
            XElement region = plot.Element(Cx + "plotAreaRegion") ?? throw new NotSupportedException("The chart part has no series.");
            List<XElement> series = region.Elements(Cx + "series").Where(item => !IsOn(item, "hidden")).ToList();
            if (series.Count == 0 || series.Any(item => Attribute(item, "layoutId") != "waterfall"))
                throw new NotSupportedException("The chart does not consist of waterfall series.");
            XElement? values = plot.Elements(Cx + "axis").FirstOrDefault(axis => axis.Element(Cx + "valScaling") != null);
            XElement? categories = plot.Elements(Cx + "axis").FirstOrDefault(axis => axis.Element(Cx + "catScaling") != null);

            var bars = new XElement(C + "barChart", Val("barDir", "col"), Val("grouping", "stacked"), Val("varyColors", "0"));
            var note = new XElement(C + "ext", new XAttribute("uri", NoteUri));
            XElement? connector = null;
            for (int index = 0; index < series.Count; index++) {
                bars.Add(RestateSeries(space, series[index], index, out XElement totals));
                note.Add(totals);
                XElement layout = series[index].Element(Cx + "layoutPr") ?? new XElement(Cx + "layoutPr");
                if (Attribute(layout.Element(Cx + "visibility"), "connectorLines") is "0" or "false") continue;
                connector ??= series[index].Element(Cx + "spPr")?.Element(A + "ln") ?? Look(null, "seriesLine").Element(A + "ln");
            }
            // A stored series fill colours every kind of column; an outline alone keeps their colours.
            XElement? look = series[0].Element(Cx + "spPr");
            for (int kind = 1; kind <= 3; kind++) {
                XElement style = look == null ? new XElement(Note + "look") : Rename(look, Note + "look")!;
                if (!style.Elements().Any(IsFill)) style.AddFirst(new XElement(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", "accent" + Text(kind)))));
                note.Add(style);
            }
            string gap = Attribute(categories?.Element(Cx + "catScaling"), "gapWidth") ?? "0.5";
            bars.Add(Val("gapWidth", Text((int)Math.Round(Math.Max(0D, Math.Min(5D, Number(gap) ?? 0.5D)) * 100D))), Val("overlap", "100"));
            if (connector != null) bars.Add(new XElement(C + "serLines", new XElement(C + "spPr", connector)));
            bars.Add(Val("axId", "1"), Val("axId", "2"));

            XElement? heading = RestateTitle(chart.Element(Cx + "title"), "title", 1400, "Chart Title");
            return new XElement(C + "chartSpace", new XAttribute(XNamespace.Xmlns + "c", C), new XAttribute(XNamespace.Xmlns + "a", A),
                Rename(space.Element(Cx + "clrMapOvr"), C + "clrMapOvr"),
                new XElement(C + "chart", heading, Val("autoTitleDeleted", heading == null ? "1" : "0"),
                    new XElement(C + "plotArea", new XElement(C + "layout"), bars,
                        RestateAxis(categories, "catAx", "1", "2", "b", "categoryAxis"), RestateAxis(values, "valAx", "2", "1", "l", "valueAxis"),
                        Rename(region.Element(Cx + "plotSurface")?.Element(Cx + "spPr"), C + "spPr"), new XElement(C + "extLst", note)),
                    RestateLegend(chart.Element(Cx + "legend")), Val("plotVisOnly", "0"), Val("dispBlanksAs", "gap")),
                Rename(space.Element(Cx + "spPr"), C + "spPr"));
        }

        private XElement RestateSeries(XElement space, XElement series, int index, out XElement totals) {
            string? id = Attribute(series.Element(Cx + "dataId"), "val");
            XElement data = space.Element(Cx + "chartData")?.Elements(Cx + "data").FirstOrDefault(item => Attribute(item, "id") == id)
                ?? throw new NotSupportedException("A series of the chart has no data.");
            XElement numbers = data.Elements(Cx + "numDim").FirstOrDefault(item => Attribute(item, "type") is null or "val")
                ?? throw new NotSupportedException("A series of the chart has no values.");
            var result = new XElement(C + "ser", Val("idx", Text(index)), Val("order", Text(index)));
            if (series.Element(Cx + "tx")?.Element(Cx + "txData")?.Element(Cx + "v")?.Value is { } name)
                result.Add(new XElement(C + "tx", new XElement(C + "strRef", new XElement(C + "strCache", Val("ptCount", "1"), Point(0, name)))));
            result.Add(Rename(series.Element(Cx + "spPr"), C + "spPr"), Val("invertIfNegative", "0"));
            foreach (XElement point in series.Elements(Cx + "dataPt"))
                if (Index(point) is int position && point.Element(Cx + "spPr") is { } look)
                    result.Add(new XElement(C + "dPt", Val("idx", Text(position)), Val("invertIfNegative", "0"), Rename(look, C + "spPr")));
            result.Add(RestateLabels(series.Element(Cx + "dataLabels")));
            if (data.Element(Cx + "strDim") is { } names) {
                if (names.Elements(Cx + "lvl").Skip(1).Any())
                    OfficeOpenXmlChartFidelityScope.Record("Only the inner names of the nested categories are drawn.");
                if (Source(names, "str") is { } source) result.Add(new XElement(C + "cat", source));
            } else if (data.Elements(Cx + "numDim").FirstOrDefault(item => Attribute(item, "type") == "cat") is { } dates && Source(dates, "num") is { } source) {
                result.Add(new XElement(C + "cat", source));
            }
            result.Add(new XElement(C + "val", Source(numbers, "num") ?? throw new NotSupportedException("The chart holds no copy of its values.")));
            totals = new XElement(Note + "totals", (series.Element(Cx + "layoutPr")?.Element(Cx + "subtotals")?.Elements(Cx + "idx") ?? Enumerable.Empty<XElement>())
                .Select(item => Int(Attribute(item, "val"))).Where(position => position != null).Select(position => new XElement(Note + "idx", new XAttribute("val", Text(position!.Value)))));
            return result;
        }

        // The cells of a dimension, or the values stored for them.
        private XElement? Source(XElement dimension, string kind) {
            XElement? formula = dimension.Element(Cx + "f");
            string? cells = formula is { Value.Length: > 0 } ? _resolve?.Invoke(formula.Value, Attribute(formula, "dir") == "row") : null;
            if (cells != null) return new XElement(C + (kind + "Ref"), new XElement(C + "f", cells));
            if (dimension.Element(Cx + "lvl") is not { } level) return null;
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
            string position = Attribute(label, "pos") ?? Attribute(parent, "pos") ?? "outEnd";
            bool inside = position is "inEnd" or "ctr" or "inBase";
            if (!inside && position != "outEnd") {
                OfficeOpenXmlChartFidelityScope.Record("Data labels are drawn at the end of their columns instead of their stored place.");
                position = "outEnd";
            }
            XElement? visible = Part("visibility");
            yield return Format(Part("numFmt"));
            yield return Rename(Part("spPr"), C + "spPr");
            // Labels over the columns take a colour that can be read there.
            yield return TextProperties(Part("txPr"), "dataLabel", 900, inside ? "bg1" : null);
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
            bool category = kind == "catAx";
            var range = new XElement(C + "scaling", Val("orientation", "minMax"));
            if (Limit("max") is string maximum) range.Add(Val("max", maximum));
            if (Limit("min") is string minimum) range.Add(Val("min", minimum));
            var result = new XElement(C + kind, Val("axId", id), range, Val("delete", axis == null || IsOn(axis, "hidden") ? "1" : "0"), Val("axPos", side));
            foreach (string lines in new[] { "majorGridlines", "minorGridlines" })
                if (axis?.Element(Cx + lines) is { } stored)
                    result.Add(new XElement(C + lines, Look(stored, lines == "majorGridlines" ? "gridlineMajor" : "gridlineMinor")));
            result.Add(RestateTitle(axis?.Element(Cx + "title"), "axisTitle", 900, "Axis Title"),
                Format(axis?.Element(Cx + "numFmt")) ?? new XElement(C + "numFmt", new XAttribute("formatCode", "General"), new XAttribute("sourceLinked", "1")),
                Val("majorTickMark", Attribute(axis?.Element(Cx + "majorTickMarks"), "type") ?? "none"),
                Val("minorTickMark", Attribute(axis?.Element(Cx + "minorTickMarks"), "type") ?? "none"),
                Val("tickLblPos", axis?.Element(Cx + "tickLabels") == null ? "none" : "low"),
                Look(axis, rule), TextProperties(axis?.Element(Cx + "txPr"), rule, 900), Val("crossAx", crossing), Val("crosses", "autoZero"));
            if (category) return result;
            result.Add(Val("crossBetween", "between"));
            if (Limit("majorUnit") is string major) result.Add(Val("majorUnit", major));
            if (Limit("minorUnit") is string minor) result.Add(Val("minorUnit", minor));
            XElement? units = axis?.Element(Cx + "units");
            if (Attribute(units, "unit") is string unit && unit != "none") {
                if (unit == "percentage") OfficeOpenXmlChartFidelityScope.Approximate("The value axis shows percentages of its values.", "The value axis shows its values instead of percentages.");
                else result.Add(new XElement(C + "dispUnits", Val("builtInUnit", unit), units!.Element(Cx + "unitsLabel") == null ? null : new XElement(C + "dispUnitsLbl")));
            }
            return result;
        }

        private XElement? RestateTitle(XElement? title, string rule, int size, string placeholder) {
            if (title == null) return null;
            XElement? stored = title.Element(Cx + "tx");
            XElement? rich = stored?.Element(Cx + "rich");
            XElement? linked = stored?.Element(Cx + "txData");
            string? text = rich != null ? string.Join("\n", rich.Elements(A + "p").Select(line => string.Concat(line.Descendants(A + "t").Select(run => run.Value))))
                : linked?.Element(Cx + "v")?.Value;
            if (text == null && linked?.Element(Cx + "f") != null) throw new NotSupportedException("The chart title is a formula without a cached value.");
            text ??= placeholder;
            if (rule == "title" && (Attribute(title, "pos") ?? "t") != "t" || (Attribute(title, "align") ?? "ctr") != "ctr")
                OfficeOpenXmlChartFidelityScope.Record("Titles are drawn centred at their usual side.");
            XElement body = TextProperties(rich ?? title.Element(Cx + "txPr"), rule, size, turned: title.Parent!.Element(Cx + "valScaling") != null);
            XElement properties = body.Element(A + "p")!.Element(A + "pPr")!.Element(A + "defRPr")!;
            body.Name = C + "rich";
            body.Element(A + "p")!.Remove();
            foreach (string line in text.Split('\n'))
                body.Add(new XElement(A + "p", new XElement(A + "pPr", new XElement(properties)), new XElement(A + "r", Rename(properties, A + "rPr"), new XElement(A + "t", line))));
            return new XElement(C + "title", new XElement(C + "tx", body), Val("overlay", IsOn(title, "overlay") ? "1" : "0"), Rename(title.Element(Cx + "spPr"), C + "spPr"));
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
                if (layer == null) continue;
                foreach (string attribute in new[] { "sz", "b", "i", "u" })
                    if (Attribute(layer, attribute) is string value) run.SetAttributeValue(attribute, value);
                foreach (XElement part in layer.Elements().Where(part => IsFill(part) || part.Name == A + "latin")) {
                    if (IsFill(part)) run.Elements().Where(IsFill).Remove();
                    else run.Elements(part.Name).Remove();
                    if (IsFill(part)) run.AddFirst(new XElement(part)); else run.Add(new XElement(part));
                }
            }
            var body = new XElement(A + "bodyPr");
            string? rotation = Attribute(stored?.Element(A + "bodyPr"), "rot") ?? (turned ? "-5400000" : null);
            if (rotation != null) body.SetAttributeValue("rot", rotation);
            if (Attribute(stored?.Element(A + "bodyPr"), "vert") is string direction) body.SetAttributeValue("vert", direction);
            return new XElement(C + "txPr", body, new XElement(A + "lstStyle"),
                new XElement(A + "p", new XElement(A + "pPr", run), new XElement(A + "endParaRPr", new XAttribute("lang", "en-US"))));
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
        public OfficeXmlNode HostColorMap => _source.HostColorMap;
        public OfficeXmlNode HostFontScheme => _source.HostFontScheme;
        public IReadOnlyList<IOfficeChartEmbeddedPackage> EmbeddedPackages(int limit) => Array.Empty<IOfficeChartEmbeddedPackage>();
        public bool IsExternalRelationship(string? id) => false;
        public void MarkEdited() => throw new NotSupportedException("A restated chart is only read.");
    }
}
