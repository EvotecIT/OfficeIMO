using System.Xml.Linq;

namespace OfficeIMO.Drawing;

/// <summary>Reports that a diagram can't be laid out from its definition, with the reason.</summary>
internal sealed class OfficeDiagramLayoutException : Exception {
    internal OfficeDiagramLayoutException(string message) : base(message) { }
}

internal enum OfficeDiagramPointKind { Document, Node, Assistant, ParentTransition, SiblingTransition }

/// <summary>A point of the data model: the document, an item, or the transition to an item or its next sibling.</summary>
internal sealed class OfficeDiagramPoint {
    internal OfficeDiagramPoint(string id, OfficeDiagramPointKind kind, XElement element) {
        Id = id;
        Kind = kind;
        Element = element;
    }

    internal string Id { get; }
    internal OfficeDiagramPointKind Kind { get; }
    internal XElement Element { get; }
    internal OfficeDiagramPoint? Parent { get; set; }
    internal int Index { get; set; }
    internal int Depth { get; set; }
    // Each item stands between its two transitions.
    internal List<OfficeDiagramPoint> Children { get; } = new();
    internal bool IsItem => Kind is OfficeDiagramPointKind.Node or OfficeDiagramPointKind.Assistant;
}

/// <summary>The items of a diagram as a tree, and the axes with which a layout definition selects them.</summary>
internal sealed class OfficeDiagramModel {
    private const int MaximumPoints = 20_000;
    private const int MaximumDepth = 64;
    // Selecting along an axis is linear, and a definition may do it for every item.
    private const int MaximumSteps = 5_000_000;
    internal static readonly XNamespace Dgm = OfficeDiagramLayoutDefinitions.SmartArtDiagram;

    private int _steps;

    private OfficeDiagramModel(OfficeDiagramPoint document, Dictionary<string, OfficeDiagramPoint> points, XElement data) {
        Document = document;
        Points = points;
        Data = data;
    }

    internal OfficeDiagramPoint Document { get; }
    internal IReadOnlyDictionary<string, OfficeDiagramPoint> Points { get; }
    internal XElement Data { get; }

    internal static OfficeDiagramModel Read(XElement data) {
        var points = new Dictionary<string, OfficeDiagramPoint>(StringComparer.OrdinalIgnoreCase);
        OfficeDiagramPoint? document = null;
        foreach (XElement element in data.Element(Dgm + "ptLst")?.Elements(Dgm + "pt") ?? Enumerable.Empty<XElement>()) {
            OfficeDiagramPointKind kind;
            switch ((string?)element.Attribute("type") ?? "node") {
                case "doc": kind = OfficeDiagramPointKind.Document; break;
                case "node": kind = OfficeDiagramPointKind.Node; break;
                case "asst": kind = OfficeDiagramPointKind.Assistant; break;
                case "parTrans": kind = OfficeDiagramPointKind.ParentTransition; break;
                case "sibTrans": kind = OfficeDiagramPointKind.SiblingTransition; break;
                default: continue;
            }
            if ((string?)element.Attribute("modelId") is not { Length: > 0 } id || points.ContainsKey(id)) continue;
            if (points.Count == MaximumPoints) throw new OfficeDiagramLayoutException("The diagram has too many items.");
            var point = new OfficeDiagramPoint(id, kind, element);
            points.Add(id, point);
            if (kind == OfficeDiagramPointKind.Document) document ??= point;
        }
        if (document == null) throw new OfficeDiagramLayoutException("The diagram has no document point.");

        var children = (data.Element(Dgm + "cxnLst")?.Elements(Dgm + "cxn") ?? Enumerable.Empty<XElement>())
            .Where(connection => ((string?)connection.Attribute("type") ?? "parOf") == "parOf")
            .ToLookup(connection => (string?)connection.Attribute("srcId") ?? string.Empty, StringComparer.OrdinalIgnoreCase);
        var open = new Stack<OfficeDiagramPoint>();
        var placed = new HashSet<OfficeDiagramPoint> { document };
        open.Push(document);
        while (open.Count > 0) {
            OfficeDiagramPoint parent = open.Pop();
            foreach (XElement connection in children[parent.Id].OrderBy(connection => (long?)OfficeDiagramNumber.Read(connection.Attribute("srcOrd")) ?? 0L)) {
                if (!points.TryGetValue((string?)connection.Attribute("destId") ?? string.Empty, out OfficeDiagramPoint? child) || !child.IsItem || !placed.Add(child)) continue;
                if (parent.Depth == MaximumDepth) throw new OfficeDiagramLayoutException("The diagram has too many levels.");
                AddChild(parent, points, placed, (string?)connection.Attribute("parTransId"), OfficeDiagramPointKind.ParentTransition);
                AddChild(parent, child);
                AddChild(parent, points, placed, (string?)connection.Attribute("sibTransId"), OfficeDiagramPointKind.SiblingTransition);
                open.Push(child);
            }
        }
        return new OfficeDiagramModel(document, points, data);
    }

    private static void AddChild(OfficeDiagramPoint parent, Dictionary<string, OfficeDiagramPoint> points, HashSet<OfficeDiagramPoint> placed, string? id, OfficeDiagramPointKind kind) {
        if (id != null && points.TryGetValue(id, out OfficeDiagramPoint? transition) && transition.Kind == kind && placed.Add(transition)) {
            AddChild(parent, transition);
        } else {
            // An item without a stored transition has one all the same.
            AddChild(parent, new OfficeDiagramPoint(string.Empty, kind, new XElement(Dgm + "pt")));
        }
    }

    private static void AddChild(OfficeDiagramPoint parent, OfficeDiagramPoint child) {
        child.Parent = parent;
        child.Depth = parent.Depth + 1;
        child.Index = parent.Children.Count;
        parent.Children.Add(child);
    }

    /// <summary>Counts work that a definition causes, so that a hostile one ends.</summary>
    internal void Charge(int steps) {
        if (_steps > MaximumSteps - steps) throw new OfficeDiagramLayoutException("The layout definition takes too much work.");
        _steps += steps;
    }

    /// <summary>
    /// The points that a definition's <c>axis</c>, <c>ptType</c>, <c>st</c>, <c>cnt</c>, <c>step</c> and
    /// <c>hideLastTrans</c> select from a point. Each is a list with one entry for each axis that is followed.
    /// </summary>
    internal List<OfficeDiagramPoint> Select(OfficeDiagramPoint context, XElement selector) {
        Charge(selector.Attributes().Sum(attribute => attribute.Value.Length) / 16);
        string[] axes = List(selector, "axis"), types = List(selector, "ptType"), starts = List(selector, "st");
        string[] counts = List(selector, "cnt"), steps = List(selector, "step"), hidden = List(selector, "hideLastTrans");
        var current = new List<OfficeDiagramPoint>();
        if (axes.Length == 0 || axes.Length == 1 && axes[0] == "none") return current;
        if (axes.Length > 16) throw new OfficeDiagramLayoutException("The layout definition follows too many axes.");
        current.Add(context);
        for (int index = 0; index < axes.Length; index++) {
            string type = At(types, index, "all");
            int start = Number(starts, index, 1), count = Number(counts, index, 0), step = Number(steps, index, 1);
            if (step == 0) step = 1;
            bool hideLast = At(hidden, index, "1") is "1" or "true";
            var next = new List<OfficeDiagramPoint>();
            foreach (OfficeDiagramPoint point in current) {
                List<OfficeDiagramPoint> found = Follow(point, axes[index]);
                Charge(found.Count + 1);
                found.RemoveAll(candidate => !IsType(candidate, type) || hideLast && axes[index] != "self" && candidate.Kind == OfficeDiagramPointKind.SiblingTransition
                    && candidate.Index >= candidate.Parent!.Children.Count - 1);
                int first = start < 0 ? found.Count + start : start - 1, taken = 0;
                for (long position = step < 0 ? Math.Min(found.Count - 1, first) : Math.Max(0, first); position >= 0 && position < found.Count && (count <= 0 || taken < count); position += step, taken++) next.Add(found[(int)position]);
            }
            current = next;
        }
        return current;
    }

    private static List<OfficeDiagramPoint> Follow(OfficeDiagramPoint point, string axis) {
        var result = new List<OfficeDiagramPoint>();
        switch (axis) {
            case "self": result.Add(point); break;
            case "ch": result.AddRange(point.Children); break;
            case "des": AddDescendants(point, result); break;
            case "desOrSelf":
                result.Add(point);
                AddDescendants(point, result);
                break;
            case "par":
                if (point.Parent != null) result.Add(point.Parent);
                break;
            case "ancst":
            case "ancstOrSelf":
                for (OfficeDiagramPoint? ancestor = axis == "ancst" ? point.Parent : point; ancestor != null; ancestor = ancestor.Parent) result.Add(ancestor);
                break;
            case "followSib":
                if (point.Parent != null) result.AddRange(point.Parent.Children.Skip(point.Index + 1));
                break;
            case "precedSib":
                if (point.Parent != null) result.AddRange(point.Parent.Children.Take(point.Index));
                break;
            case "root":
                while (point.Parent != null) point = point.Parent;
                result.Add(point);
                break;
            case "none": break;
            default: throw new OfficeDiagramLayoutException($"The layout definition uses the axis '{axis}'.");
        }
        return result;
    }

    // The depth of the tree is limited when it is read.
    private static void AddDescendants(OfficeDiagramPoint point, List<OfficeDiagramPoint> result) {
        foreach (OfficeDiagramPoint child in point.Children) {
            result.Add(child);
            AddDescendants(child, result);
        }
    }

    internal static bool IsType(OfficeDiagramPoint point, string type) => type switch {
        "all" => true,
        "doc" => point.Kind == OfficeDiagramPointKind.Document,
        "node" => point.IsItem,
        "norm" => point.Kind == OfficeDiagramPointKind.Node,
        "nonNorm" => point.Kind != OfficeDiagramPointKind.Node,
        "asst" => point.Kind == OfficeDiagramPointKind.Assistant,
        "nonAsst" => point.Kind == OfficeDiagramPointKind.Node,
        "parTrans" => point.Kind == OfficeDiagramPointKind.ParentTransition,
        "sibTrans" => point.Kind == OfficeDiagramPointKind.SiblingTransition,
        _ => false
    };

    private static string[] List(XElement element, string name) =>
        ((string?)element.Attribute(name))?.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries) ?? Array.Empty<string>();

    private static string At(string[] values, int index, string missing) => index < values.Length ? values[index] : missing;

    private static int Number(string[] values, int index, int missing) => index < values.Length && OfficeDiagramNumber.TryRead(values[index], out double value)
        ? (int)Math.Max(-1_000_000D, Math.Min(1_000_000D, value)) : missing;
}

internal static class OfficeDiagramNumber {
    internal static bool TryRead(string? text, out double value) =>
        double.TryParse(text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out value)
        && !double.IsNaN(value) && !double.IsInfinity(value) && Math.Abs(value) < 1E9D;

    internal static double? Read(XAttribute? attribute) => TryRead(attribute?.Value, out double value) ? value : null;
}
