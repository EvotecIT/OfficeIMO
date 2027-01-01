using System.Xml.Linq;

namespace OfficeIMO.Drawing;

/// <summary>A shape of a diagram, in points from the upper left corner of the frame.</summary>
internal sealed class OfficeDiagramLayoutShape {
    internal OfficeDiagramLayoutShape(OfficeDiagramLayoutNode node, double x, double y, double width, double height, double rotation) =>
        (Node, X, Y, Width, Height, Rotation) = (node, x, y, width, height, rotation);

    internal OfficeDiagramLayoutNode Node { get; }
    internal double X { get; }
    internal double Y { get; }
    internal double Width { get; }
    internal double Height { get; }
    /// <summary>Degrees, clockwise.</summary>
    internal double Rotation { get; }
    /// <summary>The preset of a connection, or null for the one that the definition names.</summary>
    internal string? Preset { get; set; }
    /// <summary>The adjustments of the preset, as Office stores them.</summary>
    internal IReadOnlyDictionary<string, double>? Adjustments { get; set; }
    /// <summary>The start and the sweep of an arc, in 60,000ths of a degree.</summary>
    internal (double Start, double Sweep)? Arc { get; set; }
    /// <summary>The corners of a line, from the upper left corner of the shape.</summary>
    internal IReadOnlyList<(double X, double Y)>? Path { get; set; }
    internal IReadOnlyList<OfficeDiagramLayoutParagraph> Paragraphs { get; set; } = Array.Empty<OfficeDiagramLayoutParagraph>();
    internal double FontSize { get; set; }
    internal double LowerFontSize { get; set; }
    /// <summary>The rectangle of the text before it is turned, which <see cref="TextRotation"/> does around its middle.</summary>
    internal (double X, double Y, double Width, double Height) TextArea { get; set; }
    /// <summary>How the text is turned on top of its shape, in degrees.</summary>
    internal double TextRotation { get; set; }
    internal (double Left, double Top, double Right, double Bottom) Margins { get; set; }
}

/// <summary>A paragraph of an item with its level below the first item of its shape.</summary>
internal readonly struct OfficeDiagramLayoutParagraph {
    internal OfficeDiagramLayoutParagraph(OfficeDiagramPoint point, XElement element, string text, int level) => (Point, Element, Text, Level) = (point, element, text, level);
    internal OfficeDiagramPoint Point { get; }
    internal XElement Element { get; }
    internal string Text { get; }
    internal int Level { get; }
}

/// <summary>
/// Places the shapes of a SmartArt diagram by the layout definition in its file: the algorithms, constraints and rules
/// of ISO/IEC 29500-1, 21.4. An algorithm or function that isn't known ends the layout with a reason.
/// </summary>
internal sealed partial class OfficeDiagramLayoutEngine {
    private const double PointsPerMillimeter = 72D / 25.4D;
    private const double MaximumFontSize = 65D;
    // Values can refer to values that later constraints set.
    private const int MaximumPasses = 8;

    private readonly OfficeDiagramModel _model;
    private readonly OfficeDiagramLayoutNode _root;
    private readonly List<OfficeDiagramLayoutNode> _nodes;
    private readonly double _width, _height;
    private readonly bool _hasTrees;
    private readonly Dictionary<OfficeDiagramLayoutNode, State> _states = new();
    private readonly List<(State Target, State Reference, double Factor, bool Upper)> _fontLimits = new();
    private readonly Dictionary<OfficeDiagramPoint, List<(XElement Paragraph, string Text, int Work)>> _texts = new();
    private readonly string _fontFamily;
    private readonly Dictionary<State, Label> _labels = new();

    private sealed class State {
        internal State(OfficeDiagramLayoutNode node) => Node = node;
        internal OfficeDiagramLayoutNode Node { get; }
        internal Dictionary<string, double> Values { get; } = new(StringComparer.Ordinal);
        internal object FontGroup { get; private set; } = new();
        // How large the text is compared with the size of its group.
        internal double FontScale { get; private set; } = 1D;
        // A text whose size was set by hand keeps it.
        internal bool KeepsFontSize { get; private set; }
        internal double FontSize { get; set; }
        internal double X { get; set; }
        internal double Y { get; set; }
        internal double Rotation { get; set; }
        // The place in a hierarchy or pyramid, from the place of the parent.
        internal double AsideX { get; set; }
        internal double AsideY { get; set; }
        // How much smaller the children are than their constraints say, so that they fit.
        internal double ShrinkWidth { get; set; } = 1D;
        internal double ShrinkHeight { get; set; } = 1D;
        internal double LastAlong { get; set; }
        internal double LastAcross { get; set; }
        internal bool BothBefore { get; set; }
        // The children that a rule makes smaller, where it names some.
        internal HashSet<State>? Shrinking { get; set; }
        internal bool Drawn { get; set; } = true;
        // What a constraint gives a value. One without a value of its own only counts where no other does.
        // The number is the depth of the node with that constraint, because an outer node decides over an inner one.
        internal Dictionary<string, int> Decided { get; } = new(StringComparer.Ordinal);
        internal Dictionary<string, double>? Unfitted { get; set; }
        internal HashSet<string> FollowsText { get; } = new(StringComparer.Ordinal);
        // The height that the text needs, and the largest that the constraints allow.
        internal double Grown { get; set; }
        internal double GrownWidth { get; set; }
        internal XElement? SameWidth { get; set; }
        internal double HeightLimit { get; set; } = double.MaxValue;
        internal XElement? SameHeight { get; set; }
        // The room a node with a fixed ratio has around it.
        internal double RoomWidth { get; set; }
        internal double RoomHeight { get; set; }
        internal Dictionary<string, double>? Adjustments { get; set; }
        internal string? Preset { get; set; }
        internal (double Start, double Sweep)? Arc { get; set; }
        internal List<(double X, double Y)>? Path { get; set; }
        // A shape whose height a constraint makes the same as its width.
        internal bool Square { get; set; }
        internal double SquareLimit { get; set; } = double.MaxValue;
        internal double PlacedWidth { get; set; }
        internal double PlacedHeight { get; set; }
        internal double Width => PlacedWidth;
        internal double Height => PlacedHeight;
        internal double CenterX => X + Width / 2D;
        internal double CenterY => Y + Height / 2D;

        internal void JoinFontGroup(object group, double scale = 1D) {
            // Shares of shares can get too small to calculate with.
            if (!(scale > 1E-6D && scale < 1E6D)) throw new OfficeDiagramLayoutException("The layout definition gives a text no usable size.");
            if (!KeepsFontSize) (FontGroup, FontScale) = (group, scale);
        }

        internal void KeepFontSize() => (FontGroup, FontScale, KeepsFontSize) = (new object(), 1D, true);
    }

    private OfficeDiagramLayoutEngine(OfficeDiagramModel model, OfficeDiagramLayoutNode root, double width, double height, string fontFamily, bool drawn) {
        _model = model;
        _root = root;
        _width = width / PointsPerMillimeter;
        _height = height / PointsPerMillimeter;
        _fontFamily = fontFamily;
        _drawn = drawn;
        _nodes = new List<OfficeDiagramLayoutNode> { root };
        _nodes.AddRange(root.Descendants());
        foreach (OfficeDiagramLayoutNode node in _nodes) _states.Add(node, new State(node));
        _hasTrees = _nodes.Any(IsHierarchy);
    }

    /// <summary>Lays a diagram out in a frame of points, or gives the reason why its definition can't be followed. Text that is drawn on this machine also has to fit in the font that replaces a missing one.</summary>
    internal static bool TryLayout(XElement data, XElement definition, double width, double height, string fontFamily,
        out IReadOnlyList<OfficeDiagramLayoutShape> shapes, out string? reason, bool drawn = false) {
        shapes = Array.Empty<OfficeDiagramLayoutShape>();
        try {
            if (!(width > 0D) || !(height > 0D) || double.IsInfinity(width) || double.IsInfinity(height)) throw new OfficeDiagramLayoutException("The frame has no size.");
            OfficeDiagramModel model = OfficeDiagramModel.Read(data);
            var engine = new OfficeDiagramLayoutEngine(model, OfficeDiagramLayoutTree.Create(model, definition), width, height, fontFamily, drawn);
            shapes = engine.Layout();
            reason = null;
            return true;
        } catch (OfficeDiagramLayoutException exception) {
            reason = exception.Message;
            return false;
        }
    }

    private List<OfficeDiagramLayoutShape> Layout() {
        foreach (OfficeDiagramLayoutNode node in _nodes) {
            _model.Charge(1 + (node.Shape?.Element(OfficeDiagramModel.Dgm + "adjLst")?.Elements().Count() ?? 0));
            if (node.Algorithm is not ("lin" or "snake" or "composite" or "cycle" or "tx" or "sp" or "conn" or "hierRoot" or "hierChild" or "pyra"))
                throw new OfficeDiagramLayoutException($"The layout definition uses the algorithm '{node.Algorithm}'.");
        }
        FitText();
        var result = new List<OfficeDiagramLayoutShape>();
        foreach (OfficeDiagramLayoutNode node in _nodes) {
            State state = _states[node];
            double rotation = state.Rotation + (OfficeDiagramNumber.Read(node.Shape?.Attribute("rot")) ?? 0D);
            (double boxWidth, double boxHeight) = Unturned(state.Width, state.Height, rotation - state.Rotation);
            double[] box = { state.CenterX - boxWidth / 2D, state.CenterY - boxHeight / 2D, boxWidth, boxHeight };
            if (box.Any(value => double.IsNaN(value) || double.IsInfinity(value))) throw new OfficeDiagramLayoutException("The layout definition gives a shape no place.");
            if (!state.Drawn || !HasShape(node) || (string?)node.Shape!.Attribute("hideGeom") is "1" or "true" && !_labels.ContainsKey(state)) continue;
            var shape = new OfficeDiagramLayoutShape(node, box[0] * PointsPerMillimeter, box[1] * PointsPerMillimeter,
                box[2] * PointsPerMillimeter, box[3] * PointsPerMillimeter, rotation) {
                Preset = state.Preset,
                Adjustments = state.Adjustments,
                Arc = state.Arc,
                Path = state.Path?.Select(point => ((point.X - box[0]) * PointsPerMillimeter, (point.Y - box[1]) * PointsPerMillimeter)).ToList(),
                FontSize = state.FontSize
            };
            if (_labels.TryGetValue(state, out Label? label)) {
                (double x, double y, double width, double height, double turn) = TextArea(state);
                shape.Paragraphs = label.Paragraphs;
                shape.LowerFontSize = SecondSize(state, state.FontSize);
                shape.TextArea = (x * PointsPerMillimeter, y * PointsPerMillimeter, width * PointsPerMillimeter, height * PointsPerMillimeter);
                shape.TextRotation = turn;
                shape.Margins = (Margin(state, "lMarg"), Margin(state, "tMarg"), Margin(state, "rMarg"), Margin(state, "bMarg"));
                if (new[] { shape.FontSize, x, y, width, height, shape.Margins.Left, shape.Margins.Top, shape.Margins.Right, shape.Margins.Bottom }.Any(value => double.IsNaN(value) || Math.Abs(value) > 1E9D))
                    throw new OfficeDiagramLayoutException("The layout definition gives a text no usable size.");
            }
            result.Add(shape);
        }
        return result;
    }

    // A turned shape fills the room that its constraints give it, so its own sides are others.
    private static (double Width, double Height) Unturned(double width, double height, double degrees) {
        double turn = Math.Abs(degrees % 180D);
        if (turn == 0D) return (width, height);
        if (turn == 90D) return (height, width);
        double cos = Math.Abs(Math.Cos(turn * Math.PI / 180D)), sin = Math.Abs(Math.Sin(turn * Math.PI / 180D)), smaller = Math.Min(width, height) / (cos + sin);
        return (smaller, smaller);
    }

    private void Evaluate() {
        for (int pass = 0; pass < MaximumPasses; pass++) {
            bool changed = false;
            _model.Charge(_nodes.Count);
            Set(_states[_root], "w", _width);
            Set(_states[_root], "h", _height);
            _fontLimits.Clear();
            foreach (OfficeDiagramLayoutNode node in _nodes) {
                State state = _states[node];
                (state.RoomWidth, state.RoomHeight) = (Get(state, "w"), Get(state, "h"));
                if (node.Algorithm == "composite" && OfficeDiagramNumber.TryRead(node.Parameter("ar", string.Empty), out double ratio) && ratio > 0D) {
                    double width = Math.Min(state.RoomWidth, state.RoomHeight * ratio);
                    Set(state, "w", width);
                    Set(state, "h", width / ratio);
                }
                foreach (XElement constraint in node.Constraints) changed |= Apply(state, constraint);
                if (node.Algorithm == "pyra") changed |= SetPyramid(state);
            }
            if (!changed) break;
        }
        // What no constraint gives a size is as large as its parent.
        foreach (OfficeDiagramLayoutNode node in _nodes) {
            State state = _states[node];
            (state.PlacedWidth, state.PlacedHeight) = (Math.Max(state.GrownWidth, Get(state, "w")), Math.Max(state.Grown, Get(state, "h")));
        }
        // A group without a shape of its own is only as large as what is in it.
        for (int index = _nodes.Count - 1; index > 0; index--) {
            OfficeDiagramLayoutNode node = _nodes[index];
            // An empty line takes no room.
            if (node.Children.Count == 0 && node.Algorithm == "lin" && !HasShape(node)) (_states[node].PlacedWidth, _states[node].PlacedHeight) = (0D, 0D);
            if (IsHierarchy(node) && !IsHierarchy(node.Parent) && !HasShape(node)) {
                State tree = _states[node];
                Branch whole = MeasureHierarchy(tree, tree.ShrinkWidth);
                if (!whole.IsEmpty) (tree.PlacedWidth, tree.PlacedHeight) = (Math.Min(tree.PlacedWidth, whole.Right - whole.Left), Math.Min(tree.PlacedHeight, whole.Bottom - whole.Top));
                continue;
            }
            if (node.Children.Count == 0 || node.Algorithm is not ("lin" or "composite") || HasShape(node) || node.Parent?.Algorithm == "pyra") continue;
            State state = _states[node];
            double width, height;
            if (node.Algorithm == "lin") {
                List<State> items = Children(state);
                bool vertical = IsVerticalLine(state);
                double along = items.Sum(item => Along(item, vertical)), across = items.Where(IsItem).Select(item => vertical ? item.Width : item.Height).DefaultIfEmpty(0D).Max();
                (width, height) = vertical ? (across, along) : (along, across);
            } else {
                var bounds = BoundsOf(CompositePlaces(state));
                (width, height) = (bounds.Right - bounds.Left, bounds.Bottom - bounds.Top);
            }
            if (width > 0D) state.PlacedWidth = Math.Min(state.PlacedWidth, width);
            if (height > 0D) state.PlacedHeight = Math.Min(state.PlacedHeight, height);
        }
    }

    private static bool HasShape(OfficeDiagramLayoutNode node) => (string?)node.Shape?.Attribute("type") is { Length: > 0 } type && type != "none";

    private static bool IsHorizontal(string type) => type is "w" or "l" or "r" or "ctrX" or "wOff" or "lOff" or "rOff" or "ctrXOff";
    private static bool IsVertical(string type) => type is "h" or "t" or "b" or "ctrY" or "hOff" or "tOff" or "bOff" or "ctrYOff";

    // How much smaller the nodes from the one with a constraint down to its target get.
    private double Shrink(OfficeDiagramLayoutNode owner, OfficeDiagramLayoutNode target, string type) {
        double shrink = 1D;
        if (!IsHorizontal(type) && !IsVertical(type) || target == owner) return shrink;
        OfficeDiagramLayoutNode child = target;
        for (OfficeDiagramLayoutNode? node = target.Parent; node != null; child = node, node = node.Parent) {
            _model.Charge(1);
            State above = _states[node];
            if (above.Shrinking == null || above.Shrinking.Contains(_states[child])) shrink *= IsHorizontal(type) ? above.ShrinkWidth : above.ShrinkHeight;
            if (node == owner) break;
        }
        return shrink;
    }

    private static bool Set(State state, string type, double value) {
        if (double.IsNaN(value) || Math.Abs(value) > 1E9D) throw new OfficeDiagramLayoutException("The layout definition gives a value that is too large.");
        if (state.Values.TryGetValue(type, out double old) && Math.Abs(old - value) <= 1E-9D * Math.Max(1D, Math.Abs(value))) return false;
        state.Values[type] = value;
        return true;
    }

    private bool Apply(State state, XElement constraint) {
        string type = (string?)constraint.Attribute("type") ?? "none", operation = (string?)constraint.Attribute("op") ?? "none";
        string reference = (string?)constraint.Attribute("refType") ?? "none";
        _model.Charge(state.Node.Algorithm == "cycle" ? 1 + state.Node.Rules.Count : 1);
        List<State> targets = Find(state, constraint, "for", "forName", "ptType");
        if (targets.Count == 0) return false;
        double factor = OfficeDiagramNumber.Read(constraint.Attribute("fact")) ?? 1D, value = 0D;
        // The items of a ring always need the room that a rule lets them give up.
        if (state.Node.Algorithm == "cycle" && type == "w" && (string?)constraint.Attribute("refFor") == "ch" && state.Node.Rules.FirstOrDefault(rule => (string?)rule.Attribute("type") == "w" && (string?)rule.Attribute("for") == "ch"
            && rule.Attribute("forName") != null && (string?)rule.Attribute("forName") == (string?)constraint.Attribute("forName")) is { } ruled && OfficeDiagramNumber.Read(ruled.Attribute("fact")) is { } least) factor = Math.Min(factor, least);
        bool isFont = IsFont(type), followsFont = IsFont(reference), final = false, weak = false;
        State? source = null;
        if (reference != "none") {
            source = Find(state, constraint, "refFor", "refForName", "refPtType").FirstOrDefault();
            if (source == null) return false;
            if (type == "h" && reference == "w" && operation == "equ" && factor == 1D && targets.Count == 1 && targets[0] == source) source.Square = true;
            if (isFont && followsFont) {
                foreach (State target in targets) {
                    if (operation is "lte" or "gte") _fontLimits.Add((target, source, factor, operation == "lte"));
                    // A size that is a share of another keeps that share when the text is made to fit.
                    else if (target.FontGroup != source.FontGroup && !source.KeepsFontSize) target.JoinFontGroup(source.FontGroup, type == reference && factor > 0D ? source.FontScale * factor : source.FontScale);
                }
                if (operation is "lte" or "gte") return false;
            }
            value = Get(source, reference);
            // A definition compares the sizes of its shapes before they get smaller to fit.
            if (source != state && (targets[0] != state || IsHierarchy(state.Node) && (type is "sp" or "sibSp" or "secSibSp"))) value /= Math.Max(1E-9D, Shrink(state.Node, source.Node, reference));
            value *= factor;
            // The distances in a node already follow its shapes.
            final |= source == state && reference is "sp" or "sibSp" or "secSibSp" || followsFont;
        } else if (OfficeDiagramNumber.Read(constraint.Attribute("val")) is { } given) {
            value = given;
        } else if (constraint.Attribute("val") != null) {
            return false;
        } else if (operation != "none") {
            // The targets are as large as each other, which their other constraints and the text decide.
            foreach (State target in targets) {
                if (isFont) target.JoinFontGroup(constraint);
                else if (type == "h") target.SameHeight = constraint;
                else if (type == "w") target.SameWidth = constraint;
            }
            return false;
        } else {
            weak = true;
        }
        // One constraint for several items gives all of them the size at which the longest text fits. The levels of a pyramid only do that when it asks for it.
        if (isFont && !followsFont && (operation == "equ" || targets[0] != state && state.Node.Algorithm != "pyra")) foreach (State target in targets) target.JoinFontGroup(constraint);
        bool changed = false;
        int depth = state.Node.Depth;
        OfficeDiagramLayoutNode? tree = source == null || final ? null : TreeOf(source.Node, state.Node);
        foreach (State target in targets) {
            double own = final || target == state ? value : value * Shrink(state.Node, target.Node, type.StartsWith("user", StringComparison.Ordinal) ? reference : type);
            // Shapes beside a hierarchy go by the size that its items have in the end.
            if (tree != null && target != state && TreeOf(target.Node, state.Node) != tree) own *= _states[tree].ShrinkWidth;
            if (operation is "lte" or "gte") {
                if (type == "h" && operation == "lte" && target.Square) target.SquareLimit = own;
                if (type == "h" && operation == "lte" && target == state) target.HeightLimit = own;
                // The size of the text decides on such a length, so the text gets smaller instead.
                if (target != state && target.FollowsText.Contains(type)) continue;
                // A limit applies to the sizes before they are made to fit.
                if (target != state && Shrink(state.Node, target.Node, type) < 1D && target.Unfitted is { } before && source?.Unfitted is { } sourceBefore && before.TryGetValue(type, out double had) && sourceBefore.TryGetValue(reference, out double from)
                    && (operation == "lte" ? had <= from * factor + 1E-9D : had >= from * factor - 1E-9D)) continue;
                double current = Get(target, type);
                own = operation == "lte" ? Math.Min(own, current) : Math.Max(own, current);
            } else if (weak) {
                if (target.Decided.ContainsKey(type)) continue;
            } else {
                if (target.Decided.TryGetValue(type, out int other) && other < depth) continue;
                target.Decided[type] = depth;
                if (followsFont) target.FollowsText.Add(type);
                // Others may refer to this height before the shape itself gets to limit it.
                if (type == "h") own = Math.Min(own, target.HeightLimit);
                if (type == "w" && target.Square) own = Math.Min(own, target.SquareLimit);
            }
            changed |= Set(target, type, type == "h" && target.Grown > 0D ? Math.Max(own, target.Grown) : type == "w" && target.GrownWidth > 0D ? Math.Max(own, target.GrownWidth) : own);
        }
        return changed;
    }

    private static bool IsFont(string type) => type is "primFontSz" or "secFontSz";

    private List<State> Find(State state, XElement constraint, string relation, string named, string typed) {
        string scope = (string?)constraint.Attribute(relation) ?? "self";
        IEnumerable<OfficeDiagramLayoutNode> nodes = scope switch {
            "ch" => state.Node.Children,
            "des" => state.Node.Descendants(),
            _ => new[] { state.Node }
        };
        var result = new List<State>();
        foreach (OfficeDiagramLayoutNode node in nodes) {
            _model.Charge(1 + (constraint.Attribute(typed) == null ? 0 : node.Presented.Count));
            if (IsNamed(node, constraint, named, typed)) result.Add(_states[node]);
        }
        return result;
    }

    // A type is that of the points a layout node presents, so a spacer has none.
    private static bool IsNamed(OfficeDiagramLayoutNode node, XElement constraint, string named, string typed) =>
        ((string?)constraint.Attribute(named) is not { Length: > 0 } name || node.Name == name)
        && ((string?)constraint.Attribute(typed) is not { } type || type == "all" || node.Presented.Any(point => OfficeDiagramModel.IsType(point, type)));

    private double Get(State state, string type) {
        if (type == "primFontSz" && state.FontSize > 0D) return state.FontSize;
        if (type == "secFontSz" && state.FontSize > 0D) return SecondSize(state, state.FontSize);
        if (state.Values.TryGetValue(type, out double value)) return value;
        bool Has(string name) => state.Values.ContainsKey(name);
        switch (type) {
            case "w":
                if (Has("l") && Has("r")) return state.Values["r"] - state.Values["l"];
                // A space or an arrow has no size unless the definition gives it one.
                if (!IsItem(state)) return 0D;
                if (state.Node.Parent == null) return _width;
                _model.Charge(1);
                return Get(_states[state.Node.Parent], "w") * _states[state.Node.Parent].ShrinkWidth;
            case "h":
                if (Has("t") && Has("b")) return state.Values["b"] - state.Values["t"];
                if (!IsItem(state)) return 0D;
                if (state.Node.Parent == null) return _height;
                _model.Charge(1);
                return Get(_states[state.Node.Parent], "h") * _states[state.Node.Parent].ShrinkHeight;
            case "l": return Has("r") ? state.Values["r"] - Get(state, "w") : Has("ctrX") ? state.Values["ctrX"] - Get(state, "w") / 2D : 0D;
            case "t": return Has("b") ? state.Values["b"] - Get(state, "h") : Has("ctrY") ? state.Values["ctrY"] - Get(state, "h") / 2D : 0D;
            case "r": return Get(state, "l") + Get(state, "w");
            case "b": return Get(state, "t") + Get(state, "h");
            case "ctrX": return Get(state, "l") + Get(state, "w") / 2D;
            case "ctrY": return Get(state, "t") + Get(state, "h") / 2D;
            case "primFontSz": return MaximumFontSize;
            case "secFontSz": return Get(state, "primFontSz") * LowerLevelSize;
            default: return 0D;
        }
    }
}
