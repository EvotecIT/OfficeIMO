using System.Xml.Linq;

namespace OfficeIMO.Drawing;

/// <summary>A layout node of a definition for one point of the data, with the values its constraints give it.</summary>
internal sealed class OfficeDiagramLayoutNode {
    internal OfficeDiagramLayoutNode(string name, string styleLabel, OfficeDiagramPoint point, OfficeDiagramLayoutNode? parent) {
        Name = name;
        StyleLabel = styleLabel;
        Point = point;
        Parent = parent;
        Depth = parent == null ? 0 : parent.Depth + 1;
    }

    internal string Name { get; }
    internal string StyleLabel { get; }
    internal OfficeDiagramPoint Point { get; }
    internal OfficeDiagramLayoutNode? Parent { get; }
    internal int Depth { get; }
    internal List<OfficeDiagramLayoutNode> Children { get; } = new();
    internal string Algorithm { get; set; } = "composite";
    internal Dictionary<string, string> Parameters { get; } = new(StringComparer.Ordinal);
    internal Dictionary<string, string> Variables { get; } = new(StringComparer.Ordinal);
    internal XElement? Shape { get; set; }
    /// <summary>The properties that the document keeps for this shape, among them what was changed by hand.</summary>
    internal XElement? Presentation { get; set; }
    internal List<OfficeDiagramPoint> Presented { get; } = new();
    internal List<XElement> Constraints { get; } = new();
    internal List<XElement> Rules { get; } = new();

    internal string Parameter(string name, string missing) => Parameters.TryGetValue(name, out string? value) ? value : missing;

    internal string? Variable(string name) {
        for (OfficeDiagramLayoutNode? node = this; node != null; node = node.Parent)
            if (node.Variables.TryGetValue(name, out string? value)) return value;
        return null;
    }

    internal IEnumerable<OfficeDiagramLayoutNode> Descendants() {
        foreach (OfficeDiagramLayoutNode child in Children) {
            yield return child;
            foreach (OfficeDiagramLayoutNode descendant in child.Descendants()) yield return descendant;
        }
    }
}

/// <summary>Follows the iterators and choices of a layout definition and makes the layout nodes for the data.</summary>
internal sealed class OfficeDiagramLayoutTree {
    private const int MaximumNodes = 20_000;
    private const int MaximumDepth = 200;
    private static readonly XNamespace Dgm = OfficeDiagramModel.Dgm;

    private readonly OfficeDiagramModel _model;
    private readonly Dictionary<string, XElement> _iterators = new(StringComparer.Ordinal);
    private int _count;

    private OfficeDiagramLayoutTree(OfficeDiagramModel model, XElement definition) {
        _model = model;
        foreach (XElement iterator in definition.Descendants(Dgm + "forEach"))
            if ((string?)iterator.Attribute("name") is { Length: > 0 } name && iterator.Attribute("ref") == null && !_iterators.ContainsKey(name)) _iterators.Add(name, iterator);
    }

    internal static OfficeDiagramLayoutNode Create(OfficeDiagramModel model, XElement definition) {
        XElement root = definition.Element(Dgm + "layoutNode") ?? throw new OfficeDiagramLayoutException("The layout definition has no layout node.");
        OfficeDiagramLayoutNode tree = new OfficeDiagramLayoutTree(model, definition).CreateNode(root, model.Document, null, 0);
        ReadPresentation(model, tree);
        return tree;
    }

    // Several shapes of one name for a point are in the order of the document.
    private static void ReadPresentation(OfficeDiagramModel model, OfficeDiagramLayoutNode tree) {
        ILookup<(string, string), XElement> kept = (model.Data.Element(Dgm + "ptLst")?.Elements(Dgm + "pt") ?? Enumerable.Empty<XElement>())
            .Where(point => (string?)point.Attribute("type") == "pres" && point.Element(Dgm + "prSet") != null)
            .ToLookup(point => ((string?)point.Element(Dgm + "prSet")!.Attribute("presName") ?? string.Empty, ((string?)point.Element(Dgm + "prSet")!.Attribute("presAssocID") ?? string.Empty).ToUpperInvariant()));
        foreach (var same in new[] { tree }.Concat(tree.Descendants()).GroupBy(node => (node.Name, node.Point.Id.ToUpperInvariant()))) {
            foreach (var (node, point) in same.Zip(kept[same.Key], (node, point) => (node, point))) node.Presentation = point.Element(Dgm + "prSet");
        }
    }

    private OfficeDiagramLayoutNode CreateNode(XElement element, OfficeDiagramPoint point, OfficeDiagramLayoutNode? parent, int depth) {
        if (++_count > MaximumNodes) throw new OfficeDiagramLayoutException("The layout definition makes too many shapes.");
        var node = new OfficeDiagramLayoutNode((string?)element.Attribute("name") ?? string.Empty, (string?)element.Attribute("styleLbl") ?? string.Empty, point, parent);
        Fill(node, element, point, depth);
        return node;
    }

    private void Fill(OfficeDiagramLayoutNode node, XElement container, OfficeDiagramPoint point, int depth) {
        if (depth > MaximumDepth) throw new OfficeDiagramLayoutException("The layout definition is nested too deeply.");
        foreach (XElement element in container.Elements()) {
            if (element.Name.Namespace != Dgm) continue;
            _model.Charge(1);
            switch (element.Name.LocalName) {
                case "layoutNode":
                    node.Children.Add(CreateNode(element, point, node, depth + 1));
                    break;
                case "forEach":
                    XElement iterator = element;
                    if ((string?)element.Attribute("ref") is { Length: > 0 } reference && !_iterators.TryGetValue(reference, out iterator!))
                        throw new OfficeDiagramLayoutException("The layout definition refers to an iterator that it doesn't have.");
                    foreach (OfficeDiagramPoint selected in _model.Select(point, iterator)) Fill(node, iterator, selected, depth + 1);
                    break;
                case "choose":
                    XElement? choice = element.Elements(Dgm + "if").FirstOrDefault(condition => Holds(node, condition, point)) ?? element.Element(Dgm + "else");
                    if (choice != null) Fill(node, choice, point, depth + 1);
                    break;
                case "alg":
                    node.Algorithm = (string?)element.Attribute("type") ?? "composite";
                    node.Parameters.Clear();
                    foreach (XElement parameter in element.Elements(Dgm + "param"))
                        if ((string?)parameter.Attribute("type") is { } name) node.Parameters[name] = (string?)parameter.Attribute("val") ?? string.Empty;
                    break;
                case "shape": node.Shape = element; break;
                case "presOf": node.Presented.AddRange(_model.Select(point, element)); break;
                case "constrLst": Add(node.Constraints, element.Elements(Dgm + "constr")); break;
                case "ruleLst": Add(node.Rules, element.Elements(Dgm + "rule")); break;
                case "varLst": ReadVariables(node, element); break;
            }
        }
    }

    private void Add(List<XElement> list, IEnumerable<XElement> elements) {
        int count = list.Count;
        list.AddRange(elements);
        _model.Charge(list.Count - count);
    }

    // The document keeps the variables that were changed for this diagram, such as its direction.
    private void ReadVariables(OfficeDiagramLayoutNode node, XElement list) {
        foreach (XElement variable in list.Elements()) node.Variables[variable.Name.LocalName] = (string?)variable.Attribute("val") ?? Missing(variable.Name.LocalName);
        XElement? changed = _model.Data.Element(Dgm + "ptLst")?.Elements(Dgm + "pt").Select(point => point.Element(Dgm + "prSet"))
            .FirstOrDefault(set => (string?)set?.Attribute("presName") == node.Name && (string?)set?.Attribute("presAssocID") == node.Point.Id
                && set?.Element(Dgm + "presLayoutVars") != null)?.Element(Dgm + "presLayoutVars");
        _model.Charge(_model.Points.Count);
        if (changed == null) return;
        foreach (XElement variable in changed.Elements()) node.Variables[variable.Name.LocalName] = (string?)variable.Attribute("val") ?? Missing(variable.Name.LocalName);
    }

    private static string Missing(string variable) => variable switch {
        "dir" => "norm",
        "hierBranch" => "std",
        "chMax" or "chPref" => "-1",
        "animOne" => "one",
        "animLvl" => "none",
        "resizeHandles" => "rel",
        _ => "0"
    };

    private bool Holds(OfficeDiagramLayoutNode node, XElement condition, OfficeDiagramPoint point) {
        string function = (string?)condition.Attribute("func") ?? string.Empty, operation = (string?)condition.Attribute("op") ?? string.Empty;
        string expected = (string?)condition.Attribute("val") ?? string.Empty;
        double value;
        _model.Charge(1);
        switch (function) {
            case "cnt": value = _model.Select(point, condition).Count; break;
            case "var":
                string argument = (string?)condition.Attribute("arg") ?? string.Empty;
                string actual = node.Variable(argument) ?? Missing(argument);
                if (!OfficeDiagramNumber.TryRead(actual, out value) || !OfficeDiagramNumber.TryRead(expected, out _)) {
                    bool same = string.Equals(actual, expected, StringComparison.Ordinal) || Truth(actual) is { } left && left == Truth(expected);
                    return operation switch {
                        "equ" => same,
                        "neq" => !same,
                        _ => false
                    };
                }
                break;
            case "pos":
            case "revPos":
            case "posEven":
            case "posOdd":
                string type = ((string?)condition.Attribute("ptType"))?.Split(' ').LastOrDefault() ?? "all";
                List<OfficeDiagramPoint> siblings = point.Parent?.Children ?? new List<OfficeDiagramPoint> { point };
                _model.Charge(siblings.Count);
                int position = siblings.Take(point.Index + 1).Count(sibling => OfficeDiagramModel.IsType(sibling, type));
                value = function switch {
                    "pos" => position,
                    "revPos" => siblings.Skip(point.Index).Count(sibling => OfficeDiagramModel.IsType(sibling, type)),
                    "posEven" => position % 2 == 0 ? 1D : 0D,
                    _ => position % 2
                };
                break;
            case "depth": value = point.Depth; break;
            case "maxDepth":
                // The depth counts from the point at which the axis starts.
                value = Levels(((string?)condition.Attribute("axis"))?.Split(' ')[0] switch {
                    "par" => point.Parent ?? point,
                    "root" => _model.Document,
                    _ => point
                });
                break;
            default: throw new OfficeDiagramLayoutException($"The layout definition uses the function '{function}'.");
        }
        if (!OfficeDiagramNumber.TryRead(expected, out double limit)) return false;
        return operation switch {
            "equ" => value == limit,
            "neq" => value != limit,
            "gt" => value > limit,
            "lt" => value < limit,
            "gte" => value >= limit,
            "lte" => value <= limit,
            _ => false
        };
    }

    private static bool? Truth(string value) => value switch {
        "1" or "true" => true,
        "0" or "false" => false,
        _ => null
    };

    private int Levels(OfficeDiagramPoint point) {
        _model.Charge(point.Children.Count + 1);
        int levels = 0;
        foreach (OfficeDiagramPoint child in point.Children)
            if (child.IsItem) levels = Math.Max(levels, 1 + Levels(child));
        return levels;
    }
}
