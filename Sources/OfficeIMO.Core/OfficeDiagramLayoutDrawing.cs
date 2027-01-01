using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

/// <summary>Writes the shapes of a diagram that was laid out by its definition as the drawing that Office stores beside its data (<c>dsp:drawing</c>).</summary>
internal sealed class OfficeDiagramLayoutDrawing {
    private const double EmusPerPoint = 12700D;
    private const double MaximumStyleCharacters = 64D * 1024D * 1024D;
    private static readonly XNamespace Dgm = OfficeDiagramModel.Dgm;
    private static readonly XNamespace Dsp = "http://schemas.microsoft.com/office/drawing/2008/diagram";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = OfficeDiagramLayoutDefinitions.DiagramRelationships;

    // The presets with one adjustment, which has no number.
    private static readonly HashSet<string> SingleAdjustment = new(StringComparer.Ordinal) {
        "roundRect", "round1Rect", "snip1Rect", "triangle", "parallelogram", "trapezoid", "hexagon", "octagon", "plus", "chevron", "homePlate", "donut", "noSmoking", "bevel",
        "can", "cube", "foldedCorner", "smileyFace", "sun", "moon", "plaque", "diagStripe", "bracketPair", "bracePair", "leftBracket", "rightBracket", "teardrop",
        "verticalScroll", "horizontalScroll", "star4", "star5", "star6", "star7", "star8", "star10", "star12", "star16", "star24", "star32"
    };

    private readonly Dictionary<string, XElement> _colors, _styles;
    private readonly Func<XElement, OfficeColor?>? _resolve;
    private readonly Dictionary<string, (int Next, int Count)> _labels = new(StringComparer.Ordinal);

    private OfficeDiagramLayoutDrawing(XElement? colors, XElement? styles, Func<XElement, OfficeColor?>? resolve) =>
        (_colors, _styles, _resolve) = (ReadLabels(colors), ReadLabels(styles), resolve);

    /// <summary>Lays a diagram out and writes its shapes, or gives the reason why that isn't possible.</summary>
    /// <param name="data">The data model (<c>dgm:dataModel</c>).</param>
    /// <param name="definition">The layout definition (<c>dgm:layoutDef</c>).</param>
    /// <param name="colors">The colours of the diagram (<c>dgm:colorsDef</c>), if there are any.</param>
    /// <param name="styles">The quick style of the diagram (<c>dgm:styleDef</c>), if there is one.</param>
    /// <param name="width">The width of the frame in points.</param>
    /// <param name="height">The height of the frame in points.</param>
    /// <param name="fontFamily">The body font of the theme.</param>
    /// <param name="resolve">Gives the literal colour for a colour element, to mix the colours of a range.</param>
    /// <param name="drawing">The drawing.</param>
    /// <param name="reason">Why there is no drawing.</param>
    /// <param name="drawn">Whether the text is drawn on this machine, with a replacement for a missing font. Office shows stored text in the real font.</param>
    internal static bool TryCreate(XElement? data, XElement? definition, XElement? colors, XElement? styles, double width, double height, string fontFamily,
        Func<XElement, OfficeColor?>? resolve, out XDocument drawing, out string? reason, bool drawn = false) {
        drawing = null!;
        if (data?.Name != Dgm + "dataModel" || definition?.Name != Dgm + "layoutDef") {
            reason = "The diagram has no layout definition.";
            return false;
        }
        if (!OfficeDiagramLayoutEngine.TryLayout(data, definition, width, height, fontFamily, out IReadOnlyList<OfficeDiagramLayoutShape> shapes, out reason, drawn)) return false;
        if (FindReason(data, shapes) is { } missing) {
            reason = missing;
            return false;
        }
        var tree = new XElement(Dsp + "spTree",
            new XElement(Dsp + "nvGrpSpPr", new XElement(Dsp + "cNvPr", new XAttribute("id", 0), new XAttribute("name", string.Empty)), new XElement(Dsp + "cNvGrpSpPr")),
            new XElement(Dsp + "grpSpPr"));
        var writer = new OfficeDiagramLayoutDrawing(colors, styles, resolve);
        foreach (string label in shapes.Select(StyleLabel)) writer._labels[label] = (0, writer._labels.TryGetValue(label, out var known) ? known.Count + 1 : 1);
        // Each shape gets a copy of its colours and style.
        if (writer._labels.Sum(label => (double)label.Value.Count * (Length(writer._colors, label.Key) + Length(writer._styles, label.Key))) > MaximumStyleCharacters) {
            reason = "The colours and styles of the diagram are too large.";
            return false;
        }
        // A shape can ask for a place further back or in front than its turn.
        tree.Add(shapes.Select((shape, index) => (Order: OfficeDiagramNumber.Read(shape.Node.Shape?.Attribute("zOrderOff")) is { } offset && offset != 0D ? index + offset + Math.Sign(offset) * 0.5D : index, Element: writer.CreateShape(shape)))
            .OrderBy(item => item.Order).Select(item => item.Element));
        drawing = new XDocument(new XElement(Dsp + "drawing", new XAttribute(XNamespace.Xmlns + "dgm", Dgm), new XAttribute(XNamespace.Xmlns + "dsp", Dsp), new XAttribute(XNamespace.Xmlns + "a", A), tree));
        return true;
    }

    private static int Length(Dictionary<string, XElement> definitions, string label) => definitions.TryGetValue(label, out XElement? definition) ? definition.ToString(SaveOptions.DisableFormatting).Length : 0;

    private static string? FindReason(XElement data, IReadOnlyList<OfficeDiagramLayoutShape> shapes) {
        foreach (XElement properties in (data.Element(Dgm + "ptLst")?.Elements(Dgm + "pt") ?? Enumerable.Empty<XElement>()).Select(point => point.Element(Dgm + "prSet")).OfType<XElement>()) {
            // A scale of one leaves a shape as it is, any other value of zero.
            if (properties.Attributes().Any(attribute => attribute.Name.LocalName.StartsWith("cust", StringComparison.Ordinal) && attribute.Name != "custT" && attribute.Value is not ("0" or "false")
                && !(attribute.Value == "100000" && attribute.Name.LocalName is "custScaleX" or "custScaleY" or "custRadScaleRad")))
                return "A shape of the diagram was moved, turned or resized by hand.";
        }
        // A picture belongs to the shape that it was put into, so it must not get lost with it.
        var placed = new HashSet<XElement>(shapes.Select(shape => shape.Node.Presentation?.Parent).OfType<XElement>());
        if ((data.Element(Dgm + "ptLst")?.Elements(Dgm + "pt") ?? Enumerable.Empty<XElement>()).Any(point => !placed.Contains(point) && point.Element(Dgm + "spPr")?.Descendants(A + "blip").Any() == true))
            return "A picture of the diagram belongs to no shape of the layout definition.";
        if (shapes.Any(shape => shape.Node.Shape?.Attribute(R + "blip")?.Value.Length > 0)) return "The layout definition has a picture of its own.";
        if (shapes.Any(HasSeveralSizes)) return "A label of the diagram has text of several sizes.";
        var shown = new HashSet<OfficeDiagramPoint>(shapes.SelectMany(shape => shape.Paragraphs).Select(paragraph => paragraph.Point));
        foreach (OfficeDiagramPoint point in shapes.Count == 0 ? Enumerable.Empty<OfficeDiagramPoint>() : Items(shapes[0].Node.Point))
            if (!shown.Contains(point) && point.Element.Element(Dgm + "t")?.Descendants(A + "t").Any(text => text.Value.Trim().Length > 0) == true)
                return "The layout definition shows an item of the diagram nowhere.";
        return shapes.Count == 0 ? "The layout definition makes no shapes." : null;
    }

    // A shape whose text size was set by hand keeps one size for its items and one for those below them.
    private static bool HasSeveralSizes(OfficeDiagramLayoutShape shape) {
        if (shape.Node.Presentation?.Attribute("custT")?.Value is not ("1" or "true")) return false;
        List<(double? Given, double Written)> sizes = shape.Paragraphs.SelectMany(paragraph => paragraph.Element.Elements().Where(run => run.Element(A + "t")?.Value.Length > 0)
            .Select(run => (OfficeDiagramNumber.Read(run.Element(A + "rPr")?.Attribute("sz")) / 100D, paragraph.Level > 0 ? shape.LowerFontSize : shape.FontSize))).ToList();
        return sizes.Any(size => size.Given != null) && sizes.Any(size => size.Given == null || Math.Abs(size.Given.Value - size.Written) > 0.5D);
    }

    private static IEnumerable<OfficeDiagramPoint> Items(OfficeDiagramPoint point) {
        while (point.Parent != null) point = point.Parent;
        var open = new Stack<OfficeDiagramPoint>();
        open.Push(point);
        while (open.Count > 0) {
            point = open.Pop();
            if (point.IsItem) yield return point;
            foreach (OfficeDiagramPoint child in point.Children) open.Push(child);
        }
    }

    private static Dictionary<string, XElement> ReadLabels(XElement? definition) {
        var result = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (XElement label in definition?.Elements(Dgm + "styleLbl") ?? Enumerable.Empty<XElement>()) result[(string?)label.Attribute("name") ?? string.Empty] = label;
        return result;
    }

    // What a definition doesn't name depends on the kind of point and its level.
    private static string StyleLabel(OfficeDiagramLayoutShape shape) {
        OfficeDiagramLayoutNode node = shape.Node;
        if (node.StyleLabel.Length > 0) return node.StyleLabel;
        bool flat = node.Parameter("dim", "2D") == "1D";
        int level = Math.Max(1, Math.Min(4, node.Point.Depth));
        return node.Point.Kind switch {
            OfficeDiagramPointKind.SiblingTransition => flat ? "sibTrans1D1" : "sibTrans2D1",
            OfficeDiagramPointKind.ParentTransition => (flat ? "parChTrans1D" : "parChTrans2D") + level.ToString(CultureInfo.InvariantCulture),
            OfficeDiagramPointKind.Assistant => "asst" + Math.Max(1, level - 1).ToString(CultureInfo.InvariantCulture),
            _ => "node" + level.ToString(CultureInfo.InvariantCulture)
        };
    }

    private XElement CreateShape(OfficeDiagramLayoutShape shape) {
        OfficeDiagramLayoutNode node = shape.Node;
        string label = StyleLabel(shape);
        (int index, int count) = _labels[label];
        _labels[label] = (index + 1, count);
        bool line = shape.Path != null || shape.Arc != null || shape.Preset == "line", hidden = (string?)node.Shape?.Attribute("hideGeom") is "1" or "true";
        XElement? style = _styles.TryGetValue(label, out XElement? given) ? given.Element(Dgm + "style") : null, colors = _colors.TryGetValue(label, out XElement? set) ? set : null;
        XElement? fill = Pick(colors?.Element(Dgm + "fillClrLst"), index, count), outline = Pick(colors?.Element(Dgm + "linClrLst"), index, count), text = Pick(colors?.Element(Dgm + "txFillClrLst"), index, count);
        // A label without colours has those of the style.
        XElement lineReference = Reference(style, "lnRef", line ? "1" : "2", outline ?? Scheme("accent1")), fillReference = Reference(style, "fillRef", "1", fill ?? Scheme("accent1"));
        XElement effectReference = Reference(style, "effectRef", "0", fill ?? Scheme("accent1")), fontReference = Reference(style, "fontRef", "minor", text);
        if (fontReference.IsEmpty && (colors == null || style == null)) fontReference.Add(Scheme(line ? "tx1" : "lt1"));
        string preset = shape.Preset ?? (string?)node.Shape?.Attribute("type") ?? "rect";
        var transform = new XElement(A + "xfrm", Point("off", "x", shape.X, "y", shape.Y), Point("ext", "cx", shape.Width, "cy", shape.Height));
        if (Angle(shape.Rotation) is var turn && turn != 0L) transform.SetAttributeValue("rot", turn);
        var properties = new XElement(Dsp + "spPr", transform);
        XElement? changed = node.Presentation?.Parent?.Element(Dgm + "spPr");
        XElement? Changed(params string[] names) => changed?.Elements().FirstOrDefault(element => element.Name.Namespace == A && names.Contains(element.Name.LocalName));
        properties.Add(hidden ? Geometry("rect", null) : Changed("prstGeom", "custGeom") ?? (line ? LineGeometry(shape) : Geometry(preset, shape.Adjustments ?? Adjustments(node, preset))));
        if (hidden || line) properties.Add(new XElement(A + "noFill"));
        else if (Changed("noFill", "solidFill", "gradFill", "pattFill", "blipFill") is { } ownFill) properties.Add(ownFill);
        else if (fillReference.Attribute("idx")?.Value == "0") properties.Add(new XElement(A + "noFill"));
        else if (fillReference.Attribute("idx")?.Value == "1") properties.Add(new XElement(A + "solidFill", fillReference.Elements()));
        if (hidden || lineReference.Attribute("idx")?.Value == "0" && Changed("ln") == null) properties.Add(new XElement(A + "ln", new XElement(A + "noFill")));
        else if (Changed("ln") is { } ownLine) properties.Add(ownLine);
        else if (line) properties.Add(new XElement(A + "ln", new XElement(A + "solidFill", lineReference.Elements()), Ends(node)));
        // Office leaves the effects of the quick style out of the drawing.
        properties.Add((hidden ? null : Changed("effectLst", "effectDag")) ?? new XElement(A + "effectLst"));
        if (!hidden && (Changed("sp3d") ?? (given?.Element(Dgm + "sp3d") is { } depth && (depth.HasElements || depth.HasAttributes) ? new XElement(A + "sp3d", depth.Attributes(), depth.Elements()) : null)) is { } solid) properties.Add(solid);
        var result = new XElement(Dsp + "sp", new XAttribute("modelId", (string?)node.Presentation?.Parent?.Attribute("modelId") ?? node.Point.Id),
            new XElement(Dsp + "nvSpPr", new XElement(Dsp + "cNvPr", new XAttribute("id", 0), new XAttribute("name", string.Empty)), new XElement(Dsp + "cNvSpPr")),
            properties, new XElement(Dsp + "style", lineReference, fillReference, hidden ? Reference(null, "effectRef", "0", Scheme("accent1")) : effectReference, fontReference));
        if (shape.Paragraphs.Count > 0) {
            result.Add(TextBody(shape));
            var area = shape.TextArea;
            var place = new XElement(Dsp + "txXfrm", Point("off", "x", area.X, "y", area.Y), Point("ext", "cx", area.Width, "cy", area.Height));
            if (Angle(shape.TextRotation) is var around && around != 0L) place.SetAttributeValue("rot", around);
            result.Add(place);
        }
        return result;
    }

    private static XElement Scheme(string name) => new(A + "schemeClr", new XAttribute("val", name));

    private static XElement Reference(XElement? style, string name, string missing, XElement? color) {
        XElement? given = style?.Element(A + name);
        return new XElement(A + name, new XAttribute("idx", (string?)given?.Attribute("idx") ?? missing), color ?? given?.Elements().FirstOrDefault());
    }

    // The colours of a list are repeated, or spread over all shapes of a label once or there and back.
    private XElement? Pick(XElement? list, int index, int count) {
        List<XElement> colors = list?.Elements().ToList() ?? new List<XElement>();
        XElement? picked = Pick(colors, (string?)list?.Attribute("meth") ?? "span", index, count, _resolve, out OfficeColor? mixed);
        if (mixed is not { } color) return picked;
        var element = new XElement(A + "srgbClr", new XAttribute("val", color.ToRgbHex()));
        if (color.A < 255) element.Add(new XElement(A + "alpha", new XAttribute("val", Whole(color.A * 100000D / 255D))));
        return element;
    }

    // Gives one of the colours, or the mixed colour for a place between two of them.
    private static XElement? Pick(List<XElement> colors, string method, int index, int count, Func<XElement, OfficeColor?>? resolve, out OfficeColor? mixed) {
        mixed = null;
        if (colors.Count < 2) return colors.FirstOrDefault();
        if (method == "repeat") return colors[index % colors.Count];
        double share = method == "cycle" ? 1D - Math.Abs(1D - 2D * index / count) : count < 2 ? 0D : index / (count - 1D);
        double position = share * (colors.Count - 1);
        int first = Math.Min(colors.Count - 2, (int)position);
        double part = position - first;
        if (part <= 1E-9D || part >= 1D - 1E-9D || resolve?.Invoke(colors[first]) is not { } from || resolve(colors[first + 1]) is not { } to) return colors[part < 0.5D ? first : first + 1];
        byte Mix(byte left, byte right) => (byte)Math.Round(left + (right - left) * part);
        mixed = OfficeColor.FromRgba(Mix(from.R, to.R), Mix(from.G, to.G), Mix(from.B, to.B), Mix(from.A, to.A));
        return null;
    }

    /// <summary>
    /// The text colours that the colours of a diagram give its shapes, by the identifier of the shape. Office writes only the
    /// text colour of the quick style into a stored drawing, and shows the one of the colours.
    /// </summary>
    /// <param name="data">The data model.</param>
    /// <param name="colors">The colours of the diagram.</param>
    /// <param name="resolve">Gives the literal colour for a colour element.</param>
    internal static Dictionary<string, OfficeColor> ReadTextColors(XElement? data, XElement? colors, Func<XElement, OfficeColor?> resolve) {
        var result = new Dictionary<string, OfficeColor>(StringComparer.OrdinalIgnoreCase);
        Dictionary<string, (List<XElement> Colors, string Method)> lists = ReadLabels(colors).Select(label => (label.Key, List: label.Value.Element(Dgm + "txFillClrLst")))
            .Where(label => label.List?.HasElements == true)
            .ToDictionary(label => label.Key, label => (label.List!.Elements().ToList(), (string?)label.List.Attribute("meth") ?? "span"), StringComparer.Ordinal);
        if (lists.Count == 0) return result;
        // The shapes of a label share its colours, so each of them is read once.
        var known = new Dictionary<XElement, OfficeColor?>();
        OfficeColor? Resolve(XElement color) => known.TryGetValue(color, out OfficeColor? value) ? value : known[color] = resolve(color);
        XElement? previous = null;
        foreach (XElement point in data?.Element(Dgm + "ptLst")?.Elements(Dgm + "pt") ?? Enumerable.Empty<XElement>()) {
            XElement? before = previous;
            previous = point;
            if ((string?)point.Attribute("modelId") is not { Length: > 0 } id || point.Element(Dgm + "prSet") is not { } shape ||
                (string?)shape.Attribute("presStyleLbl") is not { } label || !lists.TryGetValue(label, out var list)) continue;
            int count = Math.Max(1, Number(shape.Attribute("presStyleCnt"))), index = Math.Max(0, Math.Min(count - 1, Number(shape.Attribute("presStyleIdx"))));
            XElement? color = Pick(list.Colors, list.Method, index, count, Resolve, out OfficeColor? mixed);
            if ((mixed ?? (color == null ? null : Resolve(color))) is { } value) {
                result[id] = value;
                // A text that has no number among the texts isn't stored. The shape before it shows it, in the colour of the text.
                if (label == "revTx" && Number(shape.Attribute("presStyleCnt")) == 0 && (string?)before?.Attribute("modelId") is { } shown && shape.Attribute("presAssocID") is { } item
                    && item.Value == (string?)before!.Element(Dgm + "prSet")?.Attribute("presAssocID")) result[shown] = value;
            }
        }
        return result;

        static int Number(XAttribute? attribute) => int.TryParse(attribute?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : 0;
    }

    private static XElement Geometry(string preset, IEnumerable<KeyValuePair<string, double>>? adjustments) => new(A + "prstGeom", new XAttribute("prst", preset),
        new XElement(A + "avLst", adjustments?.Select(adjustment => new XElement(A + "gd", new XAttribute("name", adjustment.Key), new XAttribute("fmla", "val " + Whole(adjustment.Value).ToString(CultureInfo.InvariantCulture))))));

    private static IEnumerable<KeyValuePair<string, double>> Adjustments(OfficeDiagramLayoutNode node, string preset) {
        foreach (XElement adjustment in node.Shape?.Element(Dgm + "adjLst")?.Elements(Dgm + "adj") ?? Enumerable.Empty<XElement>()) {
            if (OfficeDiagramNumber.Read(adjustment.Attribute("idx")) is not { } index || OfficeDiagramNumber.Read(adjustment.Attribute("val")) is not { } value) continue;
            // An angle is in degrees, a length a share of the shape.
            bool angle = preset is "arc" or "blockArc" or "chord" or "pie" && !(preset == "blockArc" && index == 3D);
            yield return new KeyValuePair<string, double>(SingleAdjustment.Contains(preset) ? "adj" : "adj" + Whole(index).ToString(CultureInfo.InvariantCulture), value * (angle ? 60000D : 100000D));
        }
    }

    private static XElement LineGeometry(OfficeDiagramLayoutShape shape) {
        if (shape.Path == null && shape.Arc == null) return Geometry("line", null);
        var path = new XElement(A + "path", new XAttribute("w", Emus(shape.Width)), new XAttribute("h", Emus(shape.Height)), new XAttribute("fill", "none"));
        if (shape.Path is { } points) {
            for (int index = 0; index < points.Count; index++) path.Add(new XElement(A + (index == 0 ? "moveTo" : "lnTo"), PathPoint(points[index].X, points[index].Y)));
        } else {
            (double start, double sweep) = shape.Arc!.Value;
            double radius = shape.Width / 2D, angle = start / 60000D * Math.PI / 180D;
            path.Add(new XElement(A + "moveTo", PathPoint(radius + radius * Math.Cos(angle), radius + radius * Math.Sin(angle))),
                new XElement(A + "arcTo", new XAttribute("wR", Emus(radius)), new XAttribute("hR", Emus(radius)), new XAttribute("stAng", Whole(start)), new XAttribute("swAng", Whole(sweep))));
        }
        return new XElement(A + "custGeom", new XElement(A + "avLst"), new XElement(A + "gdLst"), new XElement(A + "ahLst"), new XElement(A + "cxnLst"),
            new XElement(A + "rect", new XAttribute("l", 0), new XAttribute("t", 0), new XAttribute("r", 0), new XAttribute("b", 0)), new XElement(A + "pathLst", path));

        static XElement PathPoint(double x, double y) => new(A + "pt", new XAttribute("x", Emus(x)), new XAttribute("y", Emus(y)));
    }

    // A line to the next item has a tip unless its definition says otherwise, and one to a child has none.
    private static IEnumerable<XElement> Ends(OfficeDiagramLayoutNode node) {
        if (node.Parameter("begSty", "noArr") == "arr") yield return new XElement(A + "headEnd", new XAttribute("type", "arrow"));
        if (node.Parameter("endSty", node.Point.Kind == OfficeDiagramPointKind.SiblingTransition ? "arr" : "noArr") == "arr") yield return new XElement(A + "tailEnd", new XAttribute("type", "arrow"));
    }

    private static XElement TextBody(OfficeDiagramLayoutShape shape) {
        OfficeDiagramLayoutNode node = shape.Node;
        bool lower = shape.Paragraphs.Any(paragraph => paragraph.Level > 0), backwards = node.Variable("dir") == "rev";
        string anchor = lower ? node.Parameter("txAnchorVertCh", "t") : node.Parameter("txAnchorVert", "mid");
        var body = new XElement(Dsp + "txBody", new XElement(A + "bodyPr", new XAttribute("spcFirstLastPara", 0), new XAttribute("vert", "horz"), new XAttribute("wrap", "square"),
            new XAttribute("lIns", Emus(shape.Margins.Left)), new XAttribute("tIns", Emus(shape.Margins.Top)), new XAttribute("rIns", Emus(shape.Margins.Right)), new XAttribute("bIns", Emus(shape.Margins.Bottom)),
            new XAttribute("numCol", 1), new XAttribute("anchor", anchor switch { "t" => "t", "b" => "b", _ => "ctr" }), new XAttribute("anchorCtr", lower && node.Parameter("txAnchorHorzCh", "none") == "ctr" ? 1 : 0),
            new XElement(A + "noAutofit")), new XElement(A + "lstStyle"));
        string first = lower ? node.Parameter(backwards ? "parTxRTLAlign" : "parTxLTRAlign", backwards ? "r" : "l") : node.Parameter(backwards ? "parTxRTLAlign" : "parTxLTRAlign", "ctr");
        string below = node.Parameter(backwards ? "shpTxRTLAlignCh" : "shpTxLTRAlignCh", backwards ? "r" : "l");
        double lowerSpace = OfficeDiagramNumber.TryRead(node.Parameter("lnSpAfChP", string.Empty), out double percent) ? Math.Max(0D, Math.Min(1000D, percent)) : 15D;
        foreach (OfficeDiagramLayoutParagraph paragraph in shape.Paragraphs) {
            bool child = paragraph.Level > 0;
            double size = child ? shape.LowerFontSize : shape.FontSize, indent = child ? OfficeDiagramLayoutEngine.Indent(size) : 0D;
            var properties = new XElement(A + "pPr", new XAttribute("marL", Emus(indent * paragraph.Level)), new XAttribute("lvl", Math.Min(8, paragraph.Level)), new XAttribute("indent", Emus(-indent)),
                new XAttribute("algn", (string?)paragraph.Element.Element(A + "pPr")?.Attribute("algn") ?? ((child ? below : first) switch { "r" => "r", "ctr" => "ctr", _ => "l" })),
                new XElement(A + "lnSpc", Percent(90D)), new XElement(A + "spcBef", Percent(0D)), new XElement(A + "spcAft", Percent(child ? lowerSpace : 35D)),
                child ? new XElement(A + "buChar", new XAttribute("char", "\u2022")) : new XElement(A + "buNone"));
            if (paragraph.Element.Element(A + "pPr")?.Element(A + "defRPr") is { } defaults) {
                properties.Add(defaults = new XElement(defaults));
                defaults.SetAttributeValue("sz", null);
            }
            var copy = new XElement(A + "p", properties);
            foreach (XElement run in paragraph.Element.Elements().Where(element => element.Name == A + "r" || element.Name == A + "br" || element.Name == A + "fld")) {
                var own = new XElement(run);
                XElement? format = own.Element(A + "rPr");
                if (format == null) own.AddFirst(format = new XElement(A + "rPr", new XAttribute("lang", "en-US")));
                format.SetAttributeValue("sz", Whole(size * 100D));
                copy.Add(own);
            }
            copy.Add(new XElement(A + "endParaRPr", new XAttribute("sz", Whole(size * 100D))));
            body.Add(copy);
        }
        return body;
    }

    private static XElement Percent(double value) => new(A + "spcPct", new XAttribute("val", Whole(value * 1000D)));

    private static XElement Point(string name, string first, double firstValue, string second, double secondValue) =>
        new(A + name, new XAttribute(first, Emus(firstValue)), new XAttribute(second, Emus(secondValue)));

    private static long Whole(double value) => (long)Math.Round(value);

    private static long Emus(double points) => Whole(points * EmusPerPoint);

    private static long Angle(double degrees) => ((Whole(degrees * 60000D) % 21600000L) + 21600000L) % 21600000L;
}
