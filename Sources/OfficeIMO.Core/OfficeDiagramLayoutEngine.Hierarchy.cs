namespace OfficeIMO.Drawing;

internal sealed partial class OfficeDiagramLayoutEngine {
    // A line straight down still has a box of a tenth of an inch.
    private const double LineBox = 7.2D / PointsPerMillimeter;

    /// <summary>
    /// A part of a hierarchy, with places from the corner of its first shape. Neighbours are pushed together until two
    /// shapes at the same height meet, so for every band of heights the outermost edges are kept, and the same for columns.
    /// </summary>
    private sealed class Branch {
        private readonly Dictionary<(long From, long To), (double Least, double Most)> _rows = new(), _columns = new();

        internal double Left { get; private set; } = double.MaxValue;
        internal double Top { get; private set; } = double.MaxValue;
        internal double Right { get; private set; } = double.MinValue;
        internal double Bottom { get; private set; } = double.MinValue;
        internal bool IsEmpty => _rows.Count == 0;
        /// <summary>The boxes to which the shapes around this part are aligned.</summary>
        internal (double Left, double Top, double Right, double Bottom) Anchor { get; set; }

        internal void Add(double left, double top, double width, double height) {
            Widen(_rows, (Round(top), Round(top + height)), left, left + width);
            Widen(_columns, (Round(left), Round(left + width)), top, top + height);
            (Left, Top, Right, Bottom) = (Math.Min(Left, left), Math.Min(Top, top), Math.Max(Right, left + width), Math.Max(Bottom, top + height));
        }

        internal void Add(Branch other, double x, double y, OfficeDiagramModel model) {
            if (other.IsEmpty) return;
            model.Charge(other._rows.Count + other._columns.Count);
            (long alongX, long alongY) = (Round(x), Round(y));
            foreach (var row in other._rows) Widen(_rows, (row.Key.From + alongY, row.Key.To + alongY), row.Value.Least + x, row.Value.Most + x);
            foreach (var column in other._columns) Widen(_columns, (column.Key.From + alongX, column.Key.To + alongX), column.Value.Least + y, column.Value.Most + y);
            (Left, Top, Right, Bottom) = (Math.Min(Left, other.Left + x), Math.Min(Top, other.Top + y), Math.Max(Right, other.Right + x), Math.Max(Bottom, other.Bottom + y));
        }

        /// <summary>How far a part has to move to come after (or before) this one with a distance between them.</summary>
        internal double Beside(Branch next, bool vertical, bool backwards, double distance, double aside, OfficeDiagramModel model) {
            var mine = vertical ? _columns : _rows;
            var others = vertical ? next._columns : next._rows;
            double? move = null;
            long shift = Round(aside);
            foreach (var other in others) {
                model.Charge(1 + mine.Count);
                foreach (var own in mine) {
                    // Rounding makes shapes that only touch overlap by a hair.
                    if (own.Key.To <= other.Key.From + shift + 2 || other.Key.To + shift <= own.Key.From + 2) continue;
                    double needed = backwards ? own.Value.Least - distance - other.Value.Most : own.Value.Most + distance - other.Value.Least;
                    move = move == null ? needed : backwards ? Math.Min(move.Value, needed) : Math.Max(move.Value, needed);
                }
            }
            return move ?? 0D;
        }

        private static long Round(double value) => (long)Math.Round(value * 1E4D);

        private static void Widen(Dictionary<(long, long), (double Least, double Most)> bands, (long, long) band, double least, double most) =>
            bands[band] = bands.TryGetValue(band, out var old) ? (Math.Min(old.Least, least), Math.Max(old.Most, most)) : (least, most);
    }

    private static bool IsHierarchy(OfficeDiagramLayoutNode? node) => node?.Algorithm is "hierRoot" or "hierChild";

    // The hierarchy around a node, below the node whose constraint is applied.
    private OfficeDiagramLayoutNode? TreeOf(OfficeDiagramLayoutNode node, OfficeDiagramLayoutNode below) {
        OfficeDiagramLayoutNode? tree = null;
        for (OfficeDiagramLayoutNode? above = _hasTrees ? node : null; above != null && above != below; above = above.Parent) {
            _model.Charge(1);
            if (IsHierarchy(above)) tree = above;
        }
        return tree;
    }

    private bool FitHierarchy(State state) {
        if (IsHierarchy(state.Node.Parent)) return false;
        Branch whole = MeasureHierarchy(state, state.ShrinkWidth);
        if (whole.IsEmpty) return false;
        (double width, double height) = (whole.Right - whole.Left, whole.Bottom - whole.Top);
        double scale = Math.Min(width > state.Width ? state.Width / width : 1D, height > state.Height ? state.Height / height : 1D);
        return Shrink(state, scale, scale);
    }

    // The parts of a hierarchy are measured once for the whole, which stands in the middle of its frame.
    private void PlaceHierarchy(State state) {
        double x = state.X, y = state.Y;
        if (!IsHierarchy(state.Node.Parent)) {
            Branch whole = MeasureHierarchy(state, state.ShrinkWidth);
            if (whole.IsEmpty) return;
            x += Align(state.Width - (whole.Right - whole.Left), state.Node.Parameter("horzAlign", "ctr")) - whole.Left;
            y += Align(state.Height - (whole.Bottom - whole.Top), state.Node.Parameter("vertAlign", "mid")) - whole.Top;
        }
        foreach (State child in Children(state)) (child.X, child.Y) = (x + child.AsideX, y + child.AsideY);
    }

    private Branch MeasureHierarchy(State state, double scale) => state.Node.Algorithm switch {
        "hierRoot" => MeasureRoot(state, scale),
        "hierChild" => MeasureItems(state, scale),
        _ => MeasureBox(state)
    };

    private static Branch MeasureBox(State state) {
        var box = new Branch { Anchor = (0D, 0D, state.Width, state.Height) };
        box.Add(0D, 0D, state.Width, state.Height);
        return box;
    }

    // An item with everything below it.
    private Branch MeasureRoot(State state, double scale) {
        List<State> children = Children(state);
        State? root = children.FirstOrDefault(child => IsShape(child.Node) && !IsHierarchy(child.Node));
        if (root == null) throw new OfficeDiagramLayoutException("The layout definition has a branch without a shape.");
        Branch result = MeasureBox(root);
        (root.AsideX, root.AsideY) = (0D, 0D);
        var below = children.Where(child => IsHierarchy(child.Node)).Select(child => (State: child, Branch: MeasureHierarchy(child, scale))).Where(part => !part.Branch.IsEmpty).ToList();
        if (below.Count == 0) return result;
        var assistants = below.Where(part => IsForAssistants(part.State.Node)).ToList();
        below.RemoveAll(part => IsForAssistants(part.State.Node));
        if (below.Count > 1 || assistants.Count > 1) throw new OfficeDiagramLayoutException("The layout definition has several groups of items below one shape.");
        string align = state.Node.Parameter("hierAlign", "tCtrCh"), side = align.Substring(0, Math.Min(1, align.Length)), along = align.Substring(side.Length);
        bool vertical = side is "t" or "b";
        double distance = Get(state, "sp") * scale, offset = Get(state, "alignOff");
        (double width, double height) = (root.Width, root.Height);
        double start = 0D;
        if (assistants.Count > 0) {
            // They stand between the shape and the other items, with the line in the middle of the shape.
            (State group, Branch others) = assistants[0];
            (double middleX, double middleY) = ((width - others.Anchor.Left - others.Anchor.Right) / 2D, (height - others.Anchor.Top - others.Anchor.Bottom) / 2D);
            (group.AsideX, group.AsideY) = side switch {
                "b" => (middleX, -distance - others.Bottom),
                "r" => (-distance - others.Right, middleY),
                "l" => (width + distance - others.Left, middleY),
                _ => (middleX, height + distance - others.Top)
            };
            result.Add(others, group.AsideX, group.AsideY, _model);
            start = distance + (vertical ? others.Bottom - others.Top : others.Right - others.Left);
        }
        if (below.Count == 0) return result;
        (State items, Branch branch) = below[0];
        (double least, double most) = along == "CtrDes" ? vertical ? (branch.Left, branch.Right) : (branch.Top, branch.Bottom)
            : vertical ? (branch.Anchor.Left, branch.Anchor.Right) : (branch.Anchor.Top, branch.Anchor.Bottom);
        double length = vertical ? width : height;
        double across = along switch {
            "L" or "T" => offset * length - least,
            "R" or "B" => length - offset * length - most,
            _ => (length - least - most) / 2D
        };
        double away = side switch {
            "b" => -start - distance - branch.Bottom,
            "r" => -start - distance - branch.Right,
            "l" => width + start + distance - branch.Left,
            _ => height + start + distance - branch.Top
        };
        (items.AsideX, items.AsideY) = vertical ? (across, away) : (away, across);
        result.Add(branch, items.AsideX, items.AsideY, _model);
        return result;
    }

    private static bool IsForAssistants(OfficeDiagramLayoutNode node) => node.Children.Any(child => IsHierarchy(child) && child.Point.Kind == OfficeDiagramPointKind.Assistant);

    // Items beside or below each other, each as near to the ones before as the shapes below them allow.
    private Branch MeasureItems(State state, double scale) {
        _model.Charge(1 + state.Node.Children.Count);
        List<State> items = Children(state).Where(child => IsShape(child.Node)).ToList();
        var result = new Branch();
        if (items.Count == 0) return result;
        if (state.Node.Parameters.ContainsKey("secLinDir")) return MeasureSides(state, items, scale);
        string direction = state.Node.Parameter("linDir", "fromL");
        bool vertical = direction is "fromT" or "fromB", backwards = direction is "fromR" or "fromB";
        string align = state.Node.Parameter("chAlign", vertical ? "l" : "t");
        double distance = Get(state, "sibSp") * scale;
        (double Left, double Top, double Right, double Bottom) anchor = (double.MaxValue, double.MaxValue, double.MinValue, double.MinValue);
        foreach (State item in items) {
            Branch branch = MeasureHierarchy(item, scale);
            double aside = align switch {
                "r" => -branch.Right,
                "b" => -branch.Bottom,
                "l" => -branch.Left,
                _ => -branch.Top
            };
            double move = result.IsEmpty ? 0D : result.Beside(branch, vertical, backwards, distance, aside, _model);
            (item.AsideX, item.AsideY) = vertical ? (aside, move) : (move, aside);
            result.Add(branch, item.AsideX, item.AsideY, _model);
            anchor = (Math.Min(anchor.Left, branch.Anchor.Left + item.AsideX), Math.Min(anchor.Top, branch.Anchor.Top + item.AsideY),
                Math.Max(anchor.Right, branch.Anchor.Right + item.AsideX), Math.Max(anchor.Bottom, branch.Anchor.Bottom + item.AsideY));
        }
        result.Anchor = anchor;
        return result;
    }

    // Items by turns on both sides of a line, which starts in the middle of the shape above or beside them.
    private Branch MeasureSides(State state, List<State> items, double scale) {
        string direction = state.Node.Parameter("linDir", "fromL"), along = state.Node.Parameter("secLinDir", "fromT");
        bool columns = direction is "fromL" or "fromR", ahead = along is "fromT" or "fromL";
        if (columns != along is "fromT" or "fromB") throw new OfficeDiagramLayoutException("The hierarchy has items on both sides of a line in an unknown order.");
        double between = Get(state, "sibSp") * scale, apart = Get(state, "secSibSp") * scale, start = 0D;
        List<(State Item, Branch Branch, double Size, double Length)> parts = items.Select(item => (Item: item, Branch: MeasureHierarchy(item, scale)))
            .Select(part => (part.Item, part.Branch, columns ? part.Branch.Right - part.Branch.Left : part.Branch.Bottom - part.Branch.Top, columns ? part.Branch.Bottom - part.Branch.Top : part.Branch.Right - part.Branch.Left)).ToList();
        // The side that is nearer to the left or the top.
        int near = direction is "fromL" or "fromT" ? 0 : 1;
        double line = parts.Where((_, index) => index % 2 == near).Select(part => part.Size).DefaultIfEmpty(0D).Max() + between / 2D;
        var result = new Branch();
        for (int row = 0; row < parts.Count; row += 2) {
            double length = 0D;
            for (int index = row; index < Math.Min(parts.Count, row + 2); index++) {
                (State item, Branch branch, _, double own) = parts[index];
                double across = index % 2 != near ? line + between / 2D : 0D, away = ahead ? start : -start - own;
                (item.AsideX, item.AsideY) = columns ? (across - branch.Left, away - branch.Top) : (away - branch.Left, across - branch.Top);
                result.Add(branch, item.AsideX, item.AsideY, _model);
                length = Math.Max(length, own);
            }
            start += length + apart;
        }
        result.Anchor = columns ? (line, result.Top, line, result.Bottom) : (result.Left, line, result.Right, line);
        return result;
    }

    // Lines without named ends go from the shape of a branch to those of the items below it.
    private (State? From, State? To) HierarchyEnds(OfficeDiagramLayoutNode node) {
        State? Root(OfficeDiagramLayoutNode? branch) => branch == null ? null : !IsHierarchy(branch) ? _states[branch]
            : branch.Children.FirstOrDefault(child => IsShape(child) && !IsHierarchy(child)) is { } shape ? _states[shape] : null;
        List<OfficeDiagramLayoutNode> all = node.Parent!.Children;
        _model.Charge(all.Count);
        int index = all.IndexOf(node);
        return (node.Parent.Parent is { Algorithm: "hierRoot" } above ? Root(above) : null, Root(all.Skip(index + 1).FirstOrDefault(IsShape)));
    }

    /// <summary>Gives the levels of a pyramid and the texts beside them their places, which the definition leaves open.</summary>
    private bool SetPyramid(State state) {
        List<State> items = Children(state).Where(child => IsShape(child.Node)).ToList();
        if (items.Count == 0) return false;
        OfficeDiagramLayoutNode node = state.Node;
        string levelName = node.Parameter("pyraLvlNode", string.Empty), textName = node.Parameter("pyraAcctTxNode", string.Empty), backName = node.Parameter("pyraAcctBkgdNode", string.Empty);
        bool before = node.Parameter("pyraAcctPos", "aft") == "bef", inverted = node.Parameter("linDir", "fromB") == "fromT", upwards = node.Parameter("txDir", "fromT") == "fromB";
        double width = Get(state, "w"), height = Get(state, "h") / items.Count, beside = Math.Max(0D, Math.Min(1D, Get(state, "pyraAcctRatio"))) * width;
        double wide = width - beside, step = wide / 2D / items.Count, middle = wide / 2D + (before ? beside : 0D);
        bool changed = false;
        for (int index = 0; index < items.Count; index++) {
            State item = items[index];
            int row = upwards ? items.Count - 1 - index : index, size = inverted ? items.Count - row : row + 1;
            (item.AsideX, item.AsideY) = (0D, row * height);
            changed |= SetBox(state, item, 0D, 0D, width, height);
            List<State> parts = Children(item);
            State? level = parts.FirstOrDefault(part => part.Node.Name == levelName);
            if (item.Node.Algorithm != "composite" || level == null) throw new OfficeDiagramLayoutException("The layout definition names no level of its pyramid.");
            changed |= SetBox(state, level, middle - size * step, 0D, 2D * size * step, height);
            Slope(level, inverted, "adj", size * 2D * step);
            foreach (State part in parts) {
                if (part == level || part.Node.Name.Length == 0 || part.Node.Name != textName && part.Node.Name != backName) continue;
                // The text beside a level starts at the narrower end of its slope, or beside the whole pyramid.
                double start = node.Parameter("pyraAcctTxMar", "step") == "stack" && part.Node.Name == textName ? wide / 2D : (size - 1) * step, left = before ? 0D : middle + start, right = before ? middle - start : width;
                changed |= SetBox(state, part, left, 0D, right - left, height);
                if (start != (size - 1) * step) continue;
                bool leftSide = before == !inverted;
                Slope(part, !inverted, leftSide ? "adj1" : "adj2", right - left);
                part.Adjustments![leftSide ? "adj2" : "adj1"] = 0D;
            }
        }
        return changed;

        void Slope(State part, bool turned, string name, double length) {
            double smaller = Math.Min(length, height), own = OfficeDiagramNumber.Read(part.Node.Shape?.Attribute("rot")) ?? 0D;
            part.Adjustments = new Dictionary<string, double> { [name] = smaller > 0D ? Math.Round(step / smaller * 100000D) : 0D };
            part.Rotation = turned && own % 360D == 0D ? 180D : 0D;
        }
    }

    private static bool SetBox(State owner, State state, double left, double top, double width, double height) {
        bool changed = false;
        foreach ((string type, double value) in new[] { ("l", left), ("t", top), ("w", width), ("h", height), ("ctrX", left + width / 2D), ("ctrY", top + height / 2D) }) {
            // What the pyramid decides, the constraints of its levels don't change.
            state.Decided[type] = owner.Node.Depth;
            changed |= Set(state, type, value);
        }
        return changed;
    }

    private void PlacePyramid(State state) {
        foreach (State item in Children(state)) (item.X, item.Y) = (state.X + item.AsideX, state.Y + item.AsideY);
    }
}
