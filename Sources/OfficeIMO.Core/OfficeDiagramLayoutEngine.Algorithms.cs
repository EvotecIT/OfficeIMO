using System.Xml.Linq;

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeDiagramLayoutEngine {
    private const int MaximumFits = 40;
    // The thickness of an arrow that no constraint gives one.
    private const double HairLine = 0.3D / PointsPerMillimeter;

    /// <summary>Gives the shapes their sizes, makes those smaller that don't fit, and places them.</summary>
    private void Arrange() {
        foreach (State state in _states.Values) (state.ShrinkWidth, state.ShrinkHeight, state.LastAlong, state.LastAcross, state.HeightLimit) = (1D, 1D, 0D, 0D, double.MaxValue);
        foreach (State state in _states.Values) (state.Unfitted, state.BothBefore, state.Shrinking) = (null, false, null);
        Evaluate();
        foreach (State state in _states.Values) state.Unfitted = new Dictionary<string, double>(state.Values) { ["w"] = Get(state, "w"), ["h"] = Get(state, "h") };
        List<OfficeDiagramLayoutNode> trees = _nodes.Where(IsHierarchy).ToList(), others = _nodes.Where(node => !IsHierarchy(node)).ToList();
        for (int fit = 0; fit < MaximumFits; fit++) {
            bool changed = false;
            _model.Charge(_nodes.Count);
            // The lines around a hierarchy need its size first.
            foreach (OfficeDiagramLayoutNode node in trees.Concat(others)) {
                State state = _states[node];
                changed |= node.Children.Count > 0 && node.Algorithm switch {
                    "lin" => FitLine(state),
                    "snake" => FitRows(state),
                    "cycle" => FitCircle(state),
                    "hierRoot" or "hierChild" => FitHierarchy(state),
                    _ => false
                };
                // What is inside a node that got smaller has to be measured again.
                if (changed) break;
            }
            if (!changed) break;
            Evaluate();
        }
        State root = _states[_root];
        (root.X, root.Y) = ((_width - root.Width) / 2D, (_height - root.Height) / 2D);
        // Parents come before their children, so every place is final when the children are placed.
        foreach (OfficeDiagramLayoutNode node in _nodes) {
            State state = _states[node];
            if (node.Children.Count == 0) continue;
            switch (node.Algorithm) {
                case "lin": PlaceLine(state); break;
                case "snake": PlaceRows(state); break;
                case "cycle": PlaceCircle(state); break;
                case "hierRoot" or "hierChild": PlaceHierarchy(state); break;
                case "pyra": PlacePyramid(state); break;
                default: PlaceComposite(state); break;
            }
        }
        foreach (OfficeDiagramLayoutNode node in _nodes)
            if (node.Algorithm == "conn") Connect(_states[node]);
    }

    private static bool Shrink(State state, double horizontal, double vertical) {
        if (horizontal >= 1D - 1E-6D && vertical >= 1D - 1E-6D) return false;
        state.ShrinkWidth *= Math.Min(1D, horizontal);
        state.ShrinkHeight *= Math.Min(1D, vertical);
        return true;
    }

    // A place between left and right, or top and bottom.
    private static double Align(double room, string alignment) => alignment switch {
        "l" or "t" => 0D,
        "r" or "b" => room,
        _ => room / 2D
    };

    private List<(State Item, double X, double Y, double Width, double Height)> CompositePlaces(State state) {
        var places = new List<(State Item, double X, double Y, double Width, double Height)>();
        foreach (State item in Children(state)) {
            // An arrow is drawn between its shapes, but its size counts at the corner where no constraint puts it.
            if (item.Node.Algorithm == "conn" && !item.Decided.ContainsKey("w")) continue;
            double left = Get(item, "l"), top = Get(item, "t");
            if (item.Node.Algorithm == "lin") {
                left += Align(Math.Max(0D, Get(item, "w") - item.Width), item.Node.Parameter("horzAlign", "ctr"));
                top += Align(Math.Max(0D, Get(item, "h") - item.Height), item.Node.Parameter("vertAlign", "mid"));
            }
            double x = left + Offset(item, "lOff") + Offset(item, "ctrXOff"), y = top + Offset(item, "tOff") + Offset(item, "ctrYOff");
            double width = item.Width + Offset(item, "wOff") + Offset(item, "rOff") - Offset(item, "lOff"), height = item.Height + Offset(item, "hOff") + Offset(item, "bOff") - Offset(item, "tOff");
            places.Add((item, x, y, Math.Max(0D, width), Math.Max(0D, height)));
        }
        return places;
    }

    private static (double Left, double Top, double Right, double Bottom) BoundsOf(List<(State Item, double X, double Y, double Width, double Height)> places) => places.Count == 0 ? default
        : (places.Min(place => place.X), places.Min(place => place.Y), places.Max(place => place.X + place.Width), places.Max(place => place.Y + place.Height));

    // The shapes stand where the constraints say. Those that stick out are moved to the middle together and made to fit.
    private void PlaceComposite(State state) {
        var places = CompositePlaces(state);
        if (places.Count == 0) return;
        if (state.Node.Parent?.Algorithm == "pyra") {
            // The pyramid has said where they are.
            foreach (var place in places) (place.Item.X, place.Item.Y, place.Item.PlacedWidth, place.Item.PlacedHeight) = (state.X + place.X, state.Y + place.Y, place.Width, place.Height);
            return;
        }
        (double left, double top, double right, double bottom) = BoundsOf(places);
        double wide = right - left > state.RoomWidth ? state.RoomWidth / (right - left) : 1D, high = bottom - top > state.RoomHeight ? state.RoomHeight / (bottom - top) : 1D;
        // Only a composite with a ratio of its own keeps the proportions of its shapes.
        if (state.Node.Parameters.ContainsKey("ar")) wide = high = Math.Min(wide, high);
        double x = state.X + Align(state.Width - (right - left) * wide, state.Node.Parameter("horzAlign", "ctr")) - left * wide;
        double y = state.Y + Align(state.Height - (bottom - top) * high, state.Node.Parameter("vertAlign", "mid")) - top * high;
        if (wide < 1D - 1E-6D || high < 1D - 1E-6D)
            foreach (State child in Children(state)) ScaleSizes(child, wide, high);
        foreach (var place in places) {
            (place.Item.PlacedWidth, place.Item.PlacedHeight) = (place.Width * wide, place.Height * high);
            (place.Item.X, place.Item.Y) = (x + place.X * wide, y + place.Y * high);
        }
    }

    // Every length in a part gets smaller with it. Shares, margins and text sizes stay.
    private void ScaleSizes(State state, double wide, double high) {
        _model.Charge(1);
        double both = Math.Min(wide, high);
        string begin = state.Node.Parameter("begPts", "auto");
        // The distances in a hierarchy keep one scale, and its lines bend between them.
        double bend = IsHierarchy(state.Node.Parent) ? both : begin.StartsWith("mid", StringComparison.Ordinal) ? wide : begin is "tCtr" or "bCtr" ? high : both;
        foreach (string type in state.Values.Keys.ToList())
            state.Values[type] *= IsHorizontal(type) ? wide : IsVertical(type) ? high : type switch {
                "sp" or "sibSp" or "secSibSp" or "diam" or "begPad" or "endPad" or "wArH" or "hArH" or "stemThick" => both,
                "bendDist" => bend,
                _ => 1D
            };
        // The slope of a pyramid is a share of the shorter side, which can be another one afterwards.
        double shorter = Math.Min(state.PlacedWidth, state.PlacedHeight), scaled = Math.Min(state.PlacedWidth * wide, state.PlacedHeight * high);
        if (state.Adjustments != null && scaled > 0D)
            foreach (string name in state.Adjustments.Keys.ToList()) state.Adjustments[name] = Math.Round(state.Adjustments[name] * wide * shorter / scaled);
        (state.AsideX, state.AsideY) = (state.AsideX * wide, state.AsideY * high);
        (state.RoomWidth, state.RoomHeight) = (state.RoomWidth * wide, state.RoomHeight * high);
        (state.PlacedWidth, state.PlacedHeight) = (state.PlacedWidth * wide, state.PlacedHeight * high);
        foreach (State child in Children(state)) ScaleSizes(child, wide, high);
    }

    private List<State> Children(State state) => state.Node.Children.Select(child => _states[child]).ToList();
    private static bool IsItem(State state) => state.Node.Algorithm is not ("sp" or "conn");

    private static double Offset(State state, string type) => state.Values.TryGetValue(type, out double value) ? value : 0D;

    private static bool IsVerticalLine(State state) => state.Node.Parameter("linDir", "fromL") is "fromT" or "fromB";

    // A space without a size of its own takes no room.
    private static double Along(State item, bool vertical) =>
        IsItem(item) ? vertical ? item.Height : item.Width : Offset(item, vertical ? "h" : "w");

    // Such a group already has its proportions when a line gets smaller, and keeps them.
    private static bool HasRatio(State item) => item.Node.Algorithm == "composite" && item.Node.Parameters.ContainsKey("ar");

    private bool FitLine(State state) {
        List<State> items = Children(state);
        bool vertical = IsVerticalLine(state);
        double available = vertical ? state.Height : state.Width, breadth = vertical ? state.Width : state.Height;
        double total = items.Sum(item => Along(item, vertical)), across = items.Where(IsItem).Select(item => vertical ? item.Width : item.Height).DefaultIfEmpty(0D).Max();
        state.Shrinking = null;
        XElement? rule = state.Node.Rules.FirstOrDefault(rule => (string?)rule.Attribute("type") == (vertical ? "h" : "w") && (string?)rule.Attribute("for") == "ch" && OfficeDiagramNumber.Read(rule.Attribute("val")) == 0D);
        double kept = 0D;
        if (rule != null) {
            var smaller = new HashSet<State>(Find(state, rule, "for", "forName", "ptType"));
            // What is a part of their size gets smaller with them.
            foreach (XElement constraint in state.Node.Constraints.Where(constraint => (string?)constraint.Attribute("for") == "ch" && (string?)constraint.Attribute("refFor") == "ch"))
                if (Find(state, constraint, "refFor", "refForName", "refPtType").FirstOrDefault() is { } source && smaller.Contains(source)) smaller.UnionWith(Find(state, constraint, "for", "forName", "ptType"));
            kept = items.Where(item => !smaller.Contains(item)).Sum(item => Along(item, vertical));
            // The others have to leave room for these.
            if (kept < available && total - kept > 0D) state.Shrinking = smaller;
            else kept = 0D;
        }
        double along = total > available * (1D + 1E-6D) ? (available - kept) / (total - kept) : 1D, beside = across > breadth * (1D + 1E-6D) ? breadth / across : 1D;
        // Each direction gets smaller by itself. Where that doesn't help, because a height follows a width, both do.
        bool both = state.Node.Parameter("fallback", "2D") != "1D"
            && (along < 1D && (Math.Abs(total - state.LastAlong) < 1E-6D * total || items.Where(IsItem).All(HasRatio)) || along >= 1D && beside < 1D && Math.Abs(across - state.LastAcross) < 1E-6D * across);
        // A single shape whose height follows its width only gets lower.
        if (both && along >= 1D && !vertical && items.Count == 1 && items[0].HeightLimit > breadth) {
            items[0].HeightLimit = breadth;
            return true;
        }
        // Shapes that are as large as their text needs don't get smaller.
        if (both && state.BothBefore) return false;
        state.BothBefore = both;
        if (along < 1D) (state.LastAlong, beside) = (total, both ? along : 1D);
        else if (beside < 1D) (state.LastAcross, along) = (across, both ? beside : 1D);
        return vertical ? Shrink(state, beside, along) : Shrink(state, along, beside);
    }

    private void PlaceLine(State state) {
        List<State> items = Children(state);
        string direction = state.Node.Parameter("linDir", "fromL");
        bool vertical = IsVerticalLine(state);
        double Across(State item) => vertical ? item.Width : item.Height;
        double available = vertical ? state.Height : state.Width, breadth = vertical ? state.Width : state.Height, total = items.Sum(item => Along(item, vertical));
        double position = Align(available - total, vertical ? state.Node.Parameter("vertAlign", "mid") : state.Node.Parameter("horzAlign", "ctr"));
        double widest = items.Where(IsItem).Select(Across).DefaultIfEmpty(0D).Max();
        double band = Align(breadth - widest, vertical ? state.Node.Parameter("horzAlign", "ctr") : state.Node.Parameter("vertAlign", "mid"));
        string place = vertical ? state.Node.Parameter("nodeHorzAlign", "ctr") : state.Node.Parameter("nodeVertAlign", "mid");
        bool backwards = direction is "fromR" or "fromB";
        foreach (State item in items) {
            double length = Along(item, vertical), start = backwards ? available - position - length : position;
            double side = band + Align(widest - Across(item), place);
            (item.X, item.Y) = vertical ? (state.X + side, state.Y + start) : (state.X + start, state.Y + side);
            position += length;
        }
    }

    private readonly struct Rows {
        internal Rows(List<State> items, bool byColumn, double length, double thickness, double between, double next, int count, double scale) =>
            (Items, ByColumn, Length, Thickness, Between, Next, Count, Scale) = (items, byColumn, length, thickness, between, next, count, scale);
        internal List<State> Items { get; }
        internal bool ByColumn { get; }
        internal double Length { get; }
        internal double Thickness { get; }
        internal double Between { get; }
        internal double Next { get; }
        internal int Count { get; }
        internal double Scale { get; }
    }

    /// <summary>Finds how many items to a row leave them largest.</summary>
    private Rows MeasureRows(State state) {
        List<State> children = Children(state), items = children.Where(IsItem).ToList();
        if (items.Count == 0) return new Rows(items, false, 0D, 0D, 0D, 0D, 1, 1D);
        bool byColumn = state.Node.Parameter("flowDir", "row") == "col";
        double width = items.Max(item => item.Width), height = items.Max(item => item.Height);
        double between = children.Where(child => !IsItem(child)).Select(space => Offset(space, byColumn ? "h" : "w")).DefaultIfEmpty(0D).Max(), next = Offset(state, "sp");
        double length = byColumn ? height : width, thickness = byColumn ? width : height;
        double available = byColumn ? state.Height : state.Width, breadth = byColumn ? state.Width : state.Height;
        int first = 1, last = items.Count, best = 1;
        if (state.Node.Parameter("bkpt", "endCnv") == "fixed") {
            first = OfficeDiagramNumber.TryRead(state.Node.Parameter("bkPtFixedVal", "2"), out double given) ? (int)Math.Max(1D, Math.Min(items.Count, given)) : 1;
            last = best = first;
        }
        double scale = 0D;
        for (int count = first; count <= last; count++) {
            int lines = (items.Count + count - 1) / count;
            double needed = count * length + (count - 1) * between, high = lines * thickness + (lines - 1) * next;
            double fit = Math.Min(1D, Math.Min(needed > 0D ? available / needed : 1D, high > 0D ? breadth / high : 1D));
            if (fit > scale + 1E-9D || count > best && fit >= scale - 1E-9D) (best, scale) = (count, fit);
        }
        return new Rows(items, byColumn, length, thickness, between, next, best, scale);
    }

    private bool FitRows(State state) {
        double scale = MeasureRows(state).Scale;
        return Shrink(state, scale, scale);
    }

    private void PlaceRows(State state) {
        Rows grid = MeasureRows(state);
        List<State> items = grid.Items;
        if (items.Count == 0) return;
        double available = grid.ByColumn ? state.Height : state.Width, breadth = grid.ByColumn ? state.Width : state.Height;
        double thickness = grid.Thickness, next = grid.Next;
        if (!grid.ByColumn && items.All(item => item.Node.Parameters.ContainsKey("ar") && item.Node.Algorithm == "composite")) {
            // Rows are as tall as the shapes in them. A distance that goes by the height of the items goes by the one their ratio leaves.
            thickness = items.Select(item => BoundsOf(CompositePlaces(item))).Max(bounds => bounds.Bottom - bounds.Top);
            if (items[0].RoomHeight > items[0].Height && state.Node.Constraints.Any(constraint => (string?)constraint.Attribute("type") == "sp" && (string?)constraint.Attribute("refType") == "h" && (string?)constraint.Attribute("refFor") == "ch"))
                next *= items[0].Height / items[0].RoomHeight;
        }
        int perRow = grid.Count, rows = (items.Count + perRow - 1) / perRow;
        double alongStart = (available - perRow * grid.Length - (perRow - 1) * grid.Between) / 2D, acrossStart = (breadth - rows * thickness - (rows - 1) * next) / 2D;
        string grow = state.Node.Parameter("grDir", "tL");
        bool right = grow is "tR" or "bR", bottom = grow is "bL" or "bR", turns = state.Node.Parameter("contDir", "sameDir") == "revDir";
        bool centered = state.Node.Parameter("off", "off") == "ctr";
        for (int index = 0; index < items.Count; index++) {
            int row = index / perRow, column = index % perRow, inRow = Math.Min(perRow, items.Count - row * perRow);
            bool back = turns && row % 2 == 1;
            if (back) column = perRow - 1 - column;
            double shift = centered && inRow < perRow ? (perRow - inRow) * (grid.Length + grid.Between) / 2D * (back ? -1D : 1D) : 0D;
            double along = alongStart + column * (grid.Length + grid.Between) + shift, across = acrossStart + row * (thickness + next);
            State item = items[index];
            double x = grid.ByColumn ? across + (thickness - item.Width) / 2D : along + (grid.Length - item.Width) / 2D;
            double y = grid.ByColumn ? along + (grid.Length - item.Height) / 2D : across + (thickness - item.Height) / 2D;
            item.X = state.X + (right ? state.Width - x - item.Width : x);
            item.Y = state.Y + (bottom ? state.Height - y - item.Height : y);
        }
    }

    private (List<(State Item, double X, double Y)> Places, double Radius) MeasureCircle(State state) {
        // Spaces stand on the ring like the shapes between them.
        List<State> items = Children(state).Where(item => item.Node.Algorithm != "conn").ToList();
        var places = new List<(State, double, double)>();
        if (items.Count == 0) return (places, 0D);
        State? center = state.Node.Parameter("ctrShpMap", "none") == "fNode" ? items[0] : null;
        if (center != null) {
            places.Add((center, 0D, 0D));
            items.RemoveAt(0);
        }
        double start = Angle(state, "stAng", 0D), span = Angle(state, "spanAng", 360D), radius = 0D;
        bool closed = Math.Abs(span) >= 359.999D;
        double step = items.Count < 2 ? 0D : closed ? span / items.Count : span / (items.Count - 1);
        // A distance without a reference gets smaller with the shapes.
        double Distance(string type) => Offset(state, type) * (state.Node.Constraints.Any(constraint => (string?)constraint.Attribute("type") == type && constraint.Attribute("refType") != null) ? 1D : state.ShrinkWidth);
        double between = Distance("sibSp"), away = Distance("sp");
        for (int index = 0; index < items.Count; index++) {
            double angle = (start + index * step) * Math.PI / 180D, x = Math.Sin(angle), y = -Math.Cos(angle);
            places.Add((items[index], x, y));
            if (center != null) radius = Math.Max(radius, Reach(center, x, y) + away + Reach(items[index], x, y));
            if (items.Count < 2 || !closed && index == items.Count - 1) continue;
            // Neighbours keep their distance along the line between them.
            double other = angle + step * Math.PI / 180D, alongX = Math.Sin(other) - x, alongY = -Math.Cos(other) - y, chord = Math.Sqrt(alongX * alongX + alongY * alongY);
            if (chord < 1E-3D) continue;
            radius = Math.Max(radius, (Reach(items[index], alongX / chord, alongY / chord) + Reach(items[(index + 1) % items.Count], alongX / chord, alongY / chord) + between) / chord);
        }
        return (places, Math.Max(0D, radius));
    }

    // How far a shape goes from its center in a direction of length one.
    private static double Reach(State state, double x, double y) {
        double halfWidth = state.Width / 2D, halfHeight = state.Height / 2D;
        if (halfWidth <= 0D || halfHeight <= 0D) return 0D;
        return IsRound(state) ? 1D / Math.Sqrt(x * x / halfWidth / halfWidth + y * y / halfHeight / halfHeight)
            : Math.Min(Math.Abs(x) < 1E-9D ? double.MaxValue : halfWidth / Math.Abs(x), Math.Abs(y) < 1E-9D ? double.MaxValue : halfHeight / Math.Abs(y));
    }

    private static (double Left, double Top, double Right, double Bottom) Bounds(List<(State Item, double X, double Y)> places, double radius) => (
        places.Min(place => place.X * radius - place.Item.Width / 2D), places.Min(place => place.Y * radius - place.Item.Height / 2D),
        places.Max(place => place.X * radius + place.Item.Width / 2D), places.Max(place => place.Y * radius + place.Item.Height / 2D));

    private bool FitCircle(State state) {
        var (places, radius) = MeasureCircle(state);
        if (places.Count == 0) return false;
        var (left, top, right, bottom) = Bounds(places, radius);
        double scale = Math.Min(right > left ? state.Width / (right - left) : 1D, bottom > top ? state.Height / (bottom - top) : 1D);
        return Shrink(state, scale, scale);
    }

    private void PlaceCircle(State state) {
        var (places, radius) = MeasureCircle(state);
        if (places.Count == 0) return;
        // The ring gets as large as the frame allows, even where its items can't.
        bool Fits(double candidate) {
            var (l, t, r, b) = Bounds(places, candidate);
            return r - l <= state.Width * (1D + 1E-9D) && b - t <= state.Height * (1D + 1E-9D);
        }
        if (places.Count > 1) {
            double high = Math.Max(radius, state.Width + state.Height);
            for (int step = 0; step < 50; step++) {
                double middle = (radius + high) / 2D;
                if (Fits(middle)) radius = middle;
                else high = middle;
            }
        }
        var (left, top, right, bottom) = Bounds(places, radius);
        bool turns = state.Node.Parameter("rotPath", "none") == "alongPath";
        double centerX = state.CenterX - (left + right) / 2D, centerY = state.CenterY - (top + bottom) / 2D;
        foreach (var place in places) {
            place.Item.X = centerX + place.X * radius - place.Item.Width / 2D;
            place.Item.Y = centerY + place.Y * radius - place.Item.Height / 2D;
            if (turns && (place.X != 0D || place.Y != 0D)) place.Item.Rotation = Math.Atan2(place.X, -place.Y) * 180D / Math.PI;
        }
        // The arrows follow the diameter that the ring has in the end.
        if (state.Values.TryGetValue("diam", out double diameter) && diameter > 0D && radius > 0D) {
            foreach (State arrow in Children(state).Where(child => child.Node.Algorithm == "conn"))
                foreach (string type in new[] { "userA", "diam", "wArH", "hArH", "stemThick" })
                    if (arrow.Values.TryGetValue(type, out double value)) arrow.Values[type] = value * 2D * radius / diameter;
            state.Values["diam"] = 2D * radius;
        }
        // Arrows along the ring need its center.
        (state.Values["userCenterX"], state.Values["userCenterY"]) = (centerX, centerY);
    }

    private static double Angle(State state, string name, double missing) =>
        OfficeDiagramNumber.TryRead(state.Node.Parameter(name, string.Empty), out double value) ? value % 360D == 0D && value != 0D ? Math.Sign(value) * 360D : value % 360D : missing;

    private void Connect(State state) {
        OfficeDiagramLayoutNode node = state.Node;
        (State? from, State? to) = Ends(node);
        if (from == null || to == null || node.Parent == null) {
            state.Drawn = false;
            return;
        }
        bool flat = node.Parameter("dim", "2D") == "1D";
        (string begin, string end) = Sites(from, to, node.Parameter("begPts", "auto"), node.Parameter("endPts", "auto"));
        State ring = _states[node.Parent];
        bool onRing = begin == "radial" && ring.Values.ContainsKey("userCenterX");
        double thickness = flat ? 0D : Math.Max(Get(state, "h"), HairLine);
        string route = node.Parameter("connRout", "stra");
        if (route == "bend") {
            Bend(state, Edge(from, to.CenterX, to.CenterY, begin), Edge(to, from.CenterX, from.CenterY, end), begin, end);
            return;
        }
        if (route is "curve" or "longCurve" && (onRing || state.Values.ContainsKey("diam"))) {
            Curve(state, ring, from, to, onRing, flat, thickness);
            return;
        }
        (double X, double Y) first, last;
        if (onRing) {
            (double middleX, double middleY) = (ring.Values["userCenterX"], ring.Values["userCenterY"]);
            (double start, double sweep, double radius) = AlongRing(from, to, middleX, middleY, Angle(ring, "spanAng", 360D) >= 0D);
            first = (middleX + radius * Math.Cos(start), middleY + radius * Math.Sin(start));
            last = (middleX + radius * Math.Cos(start + sweep), middleY + radius * Math.Sin(start + sweep));
        } else {
            first = Edge(from, to.CenterX, to.CenterY, begin);
            last = Edge(to, from.CenterX, from.CenterY, end);
        }
        double width = last.X - first.X, height = last.Y - first.Y, distance = Math.Sqrt(width * width + height * height);
        double angle = Math.Atan2(height, width) * 180D / Math.PI;
        double begPad = Pad(state, "begPad", distance), length = Math.Max(0D, distance - begPad - Pad(state, "endPad", distance));
        double along = distance > 0D ? (begPad + length / 2D) / distance : 0.5D;
        (state.PlacedWidth, state.PlacedHeight) = (length, thickness);
        state.X = first.X + width * along - length / 2D;
        state.Y = first.Y + height * along - thickness / 2D;
        state.Rotation = angle < 0D ? angle + 360D : angle;
        if (flat) state.Preset = "line";
        else {
            bool backwards = node.Parameter("begSty", "noArr") == "arr", forwards = node.Parameter("endSty", "arr") == "arr";
            state.Preset = backwards ? forwards ? "leftRightArrow" : "leftArrow" : forwards ? "rightArrow" : "rect";
            state.Adjustments = forwards || backwards ? new Dictionary<string, double> { ["adj1"] = 60000D, ["adj2"] = 50000D } : null;
        }
        // A label stands upright in the middle.
        bool sideways = Math.Abs(height) > Math.Abs(width);
        foreach (State label in Children(state)) {
            (label.PlacedWidth, label.PlacedHeight) = sideways ? (thickness * 0.6D, length * 0.7D) : (length * 0.7D, thickness * 0.6D);
            (label.X, label.Y) = (state.CenterX - label.Width / 2D, state.CenterY - label.Height / 2D);
        }
    }

    // A line that leaves and reaches its shapes at right angles, with one or two corners.
    private void Bend(State state, (double X, double Y) first, (double X, double Y) last, string begin, string end) {
        bool Upright(string point) => point switch {
            "tCtr" or "bCtr" => true,
            "midL" or "midR" => false,
            _ => Math.Abs(last.Y - first.Y) > Math.Abs(last.X - first.X)
        };
        bool starts = Upright(begin), stops = Upright(end);
        // Ends that differ by no more than the calculation can tell are one below or beside the other.
        last = (Math.Abs(last.X - first.X) < 1E-6D ? first.X : last.X, Math.Abs(last.Y - first.Y) < 1E-6D ? first.Y : last.Y);
        var points = new List<(double X, double Y)> { first };
        if (starts != stops) points.Add(starts ? (first.X, last.Y) : (last.X, first.Y));
        else if (starts && first.X != last.X) points.AddRange(new[] { (first.X, CornerAt(state, first.Y, last.Y)), (last.X, CornerAt(state, first.Y, last.Y)) });
        else if (!starts && first.Y != last.Y) points.AddRange(new[] { (CornerAt(state, first.X, last.X), first.Y), (CornerAt(state, first.X, last.X), last.Y) });
        points.Add(last);
        (state.X, state.Y) = (points.Min(point => point.X), points.Min(point => point.Y));
        (state.PlacedWidth, state.PlacedHeight) = (points.Max(point => point.X) - state.X, points.Max(point => point.Y) - state.Y);
        if (state.Width == 0D) (state.X, state.PlacedWidth) = (state.X - LineBox / 2D, LineBox);
        if (state.Height == 0D) (state.Y, state.PlacedHeight) = (state.Y - LineBox / 2D, LineBox);
        (state.Rotation, state.Path) = (0D, points);
    }

    // The corner stands in the middle, or at a distance from the end that the definition names. Without a distance it is at the other end.
    private double CornerAt(State state, double first, double last) {
        string point = state.Node.Parameter("bendPt", "def");
        if (point is "beg" or "end" && !state.Values.ContainsKey("bendDist")) return point == "beg" ? last : first;
        double distance = Offset(state, "bendDist");
        for (OfficeDiagramLayoutNode? above = state.Node.Parent; above != null; above = above.Parent) {
            _model.Charge(1);
            if (IsHierarchy(above)) distance *= _states[above].ShrinkWidth;
        }
        if (point is not ("beg" or "end") || distance <= 0D || distance >= Math.Abs(last - first)) return (first + last) / 2D;
        return point == "beg" ? first + Math.Sign(last - first) * distance : last - Math.Sign(last - first) * distance;
    }

    // An arrow along a circle has the box of the whole circle, and angles for its ends.
    private void Curve(State state, State ring, State from, State to, bool onRing, bool flat, double thickness) {
        double middleX, middleY, start, sweep, radius;
        (string begin, string end) = Sites(from, to, state.Node.Parameter("begPts", "auto"), state.Node.Parameter("endPts", "auto"));
        bool isLong = state.Node.Parameter("connRout", "stra") == "longCurve", clockwise = true;
        if (onRing) {
            (middleX, middleY) = (ring.Values["userCenterX"], ring.Values["userCenterY"]);
            clockwise = Angle(ring, "spanAng", 360D) >= 0D;
            (start, sweep, radius) = AlongRing(from, to, middleX, middleY, clockwise);
        } else {
            (double X, double Y) first = Edge(from, to.CenterX, to.CenterY, begin), last = Edge(to, from.CenterX, from.CenterY, end);
            double x = last.X - first.X, y = last.Y - first.Y, chord = Math.Sqrt(x * x + y * y);
            double diameter = FromDistance(state, "diam", chord, Offset(state, "diam"));
            // The long way around goes through the other side of the circle.
            clockwise = diameter >= 0D != isLong;
            radius = Math.Max(Math.Abs(diameter) / 2D, chord / 2D);
            double away = chord > 0D ? Math.Sqrt(Math.Max(0D, radius * radius - chord * chord / 4D)) / chord : 0D;
            if (clockwise == isLong) away = -away;
            (middleX, middleY) = ((first.X + last.X) / 2D - y * away, (first.Y + last.Y) / 2D + x * away);
            start = Math.Atan2(first.Y - middleY, first.X - middleX);
            sweep = Math.Atan2(last.Y - middleY, last.X - middleX) - start;
            if (clockwise && sweep < 0D) sweep += 2D * Math.PI;
            if (!clockwise && sweep > 0D) sweep -= 2D * Math.PI;
        }
        if (radius <= 0D) {
            state.Drawn = false;
            return;
        }
        double turn = clockwise ? 1D : -1D, distance = 2D * radius * Math.Sin((isLong ? Math.Abs(sweep) : Math.Min(Math.PI, Math.Abs(sweep))) / 2D);
        double begPad = Pad(state, "begPad", distance) / radius, endPad = Pad(state, "endPad", distance) / radius;
        start += turn * begPad;
        sweep = turn * Math.Max(0D, Math.Abs(sweep) - begPad - endPad);
        double stem = thickness * 0.6D, headWidth = thickness * 0.7D, headLength = thickness / 2D, outer = radius + (flat ? 0D : thickness * 0.65D);
        if (!flat && state.Values.TryGetValue("stemThick", out double thick) && thick != 0D) {
            (stem, headWidth, headLength) = (Math.Abs(thick), Math.Abs(Offset(state, "wArH")) * 1.35D, Math.Abs(Offset(state, "hArH")) / 2D);
            outer = radius + headWidth;
        }
        (state.X, state.Y, state.PlacedWidth, state.PlacedHeight, state.Rotation) = (middleX - outer, middleY - outer, 2D * outer, 2D * outer, 0D);
        static double Degrees(double angle) => ((angle * 180D / Math.PI) % 360D + 360D) % 360D * 60000D;
        if (flat) {
            state.Arc = (Degrees(start), sweep * 180D / Math.PI * 60000D);
            return;
        }
        double head = Math.Min(Math.Abs(sweep), headLength / radius), side = 2D * outer;
        state.Preset = clockwise ? "circularArrow" : "leftCircularArrow";
        state.Adjustments = new Dictionary<string, double> {
            ["adj1"] = stem / side * 100000D, ["adj2"] = head * 180D / Math.PI * 60000D, ["adj3"] = Degrees(start + sweep - turn * head),
            ["adj4"] = Degrees(start), ["adj5"] = headWidth / side * 100000D
        };
    }

    private static double Pad(State state, string type, double distance) => FromDistance(state, type, distance, distance * (type == "begPad" ? 0.25D : 0.22D));

    // A value of an arrow that can be a part of the distance between its ends.
    private static double FromDistance(State state, string type, double distance, double value) {
        foreach (var constraint in state.Node.Constraints.Where(constraint => (string?)constraint.Attribute("type") == type)) {
            double factor = OfficeDiagramNumber.Read(constraint.Attribute("fact")) ?? 1D;
            string reference = (string?)constraint.Attribute("refType") ?? "none";
            value = reference == "connDist" ? distance * factor : reference == "none" ? OfficeDiagramNumber.Read(constraint.Attribute("val")) ?? 0D : Offset(state, type);
        }
        return value;
    }

    private (State? From, State? To) Ends(OfficeDiagramLayoutNode node) {
        OfficeDiagramPoint? transition = node.Point.IsItem ? null : node.Point;
        string source = node.Parameter("srcNode", string.Empty), target = node.Parameter("dstNode", string.Empty);
        if (transition?.Parent != null && (source.Length > 0 || target.Length > 0)) {
            List<OfficeDiagramPoint> siblings = transition.Parent.Children;
            OfficeDiagramPoint? start, stop;
            if (transition.Kind == OfficeDiagramPointKind.ParentTransition) (start, stop) = (transition.Parent, siblings[transition.Index + 1]);
            else (start, stop) = (siblings[transition.Index - 1], siblings[transition.Index + 2 < siblings.Count ? transition.Index + 2 : 1]);
            if ((Named(start, source) ?? Sibling(node, source) ?? Beside(node, source, false), Named(stop, target) ?? Sibling(node, target) ?? Beside(node, target, true)) is ({ } begin, { } end)) return (begin, end);
        } else if (Sibling(node, source) is { } first && Sibling(node, target) is { } last) {
            return (first, last);
        }
        if (IsHierarchy(node.Parent)) return HierarchyEnds(node);
        List<OfficeDiagramLayoutNode> all = node.Parent?.Children ?? new List<OfficeDiagramLayoutNode>();
        int index = all.IndexOf(node);
        _model.Charge(all.Count);
        OfficeDiagramLayoutNode? previous = index < 0 ? null : all.Take(index).LastOrDefault(IsShape), following = all.Skip(index + 1).FirstOrDefault(IsShape);
        // The lines of a radial diagram start at its center.
        if (node.Parent?.Algorithm == "cycle" && node.Parent.Parameter("ctrShpMap", "none") == "fNode" && transition?.Kind == OfficeDiagramPointKind.ParentTransition) previous = all.FirstOrDefault(IsShape);
        if (following == null && node.Parent?.Algorithm == "cycle") following = all.Skip(node.Parent.Parameter("ctrShpMap", "none") == "fNode" ? 1 : 0).FirstOrDefault(IsShape);
        return (previous == null ? null : _states[previous], following == null ? null : _states[following]);
    }

    // The shape next to a connection, where the definition doesn't name one.
    private State? Beside(OfficeDiagramLayoutNode node, string name, bool after) {
        if (name.Length > 0 || node.Parent == null) return null;
        if (IsHierarchy(node.Parent)) return after ? HierarchyEnds(node).To : HierarchyEnds(node).From;
        int index = node.Parent.Children.IndexOf(node);
        _model.Charge(node.Parent.Children.Count);
        return (after ? node.Parent.Children.Skip(index + 1).FirstOrDefault(IsShape) : node.Parent.Children.Take(index).LastOrDefault(IsShape)) is { } found ? _states[found] : null;
    }

    private State? Sibling(OfficeDiagramLayoutNode node, string name) =>
        name.Length > 0 && node.Parent?.Children.FirstOrDefault(sibling => sibling.Name == name) is { } found ? _states[found] : null;

    private static bool IsShape(OfficeDiagramLayoutNode node) => node.Algorithm is not ("conn" or "sp");

    private Dictionary<(string, OfficeDiagramPoint), OfficeDiagramLayoutNode>? _named;

    private State? Named(OfficeDiagramPoint point, string name) {
        if (_named == null) {
            _named = new Dictionary<(string, OfficeDiagramPoint), OfficeDiagramLayoutNode>();
            foreach (OfficeDiagramLayoutNode node in _nodes) if (!_named.ContainsKey((node.Name, node.Point))) _named.Add((node.Name, node.Point), node);
        }
        return _named.TryGetValue((name, point), out OfficeDiagramLayoutNode? found) ? _states[found] : null;
    }

    private static bool IsRound(State state) => (string?)state.Node.Shape?.Attribute("type") is "ellipse" or "donut" or "circularArrow";

    // Of several places that a definition offers for the ends of a connection, the nearest ones are taken.
    private static (string Begin, string End) Sites(State from, State to, string begin, string end) {
        (string, string) best = (begin, end);
        if (begin.IndexOf(' ') < 0 && end.IndexOf(' ') < 0) return best;
        double nearest = double.MaxValue;
        foreach (string first in begin.Split(' ').Take(9)) foreach (string last in end.Split(' ').Take(9)) {
            (double X, double Y) start = Edge(from, to.CenterX, to.CenterY, first), stop = Edge(to, from.CenterX, from.CenterY, last);
            double distance = (stop.X - start.X) * (stop.X - start.X) + (stop.Y - start.Y) * (stop.Y - start.Y);
            if (distance < nearest) (best, nearest) = ((first, last), distance);
        }
        return best;
    }

    private static (double X, double Y) Edge(State state, double towardsX, double towardsY, string point) {
        double left = state.X, top = state.Y, right = left + state.Width, bottom = top + state.Height;
        switch (point) {
            case "tCtr": return (state.CenterX, top);
            case "bCtr": return (state.CenterX, bottom);
            case "midL": return (left, state.CenterY);
            case "midR": return (right, state.CenterY);
            case "tL": return (left, top);
            case "tR": return (right, top);
            case "bL": return (left, bottom);
            case "bR": return (right, bottom);
            case "ctr": return (state.CenterX, state.CenterY);
        }
        double x = towardsX - state.CenterX, y = towardsY - state.CenterY, halfWidth = state.Width / 2D, halfHeight = state.Height / 2D;
        if (x == 0D && y == 0D || halfWidth <= 0D || halfHeight <= 0D) return (state.CenterX, state.CenterY);
        double distance = Math.Sqrt(x * x + y * y), reach = Reach(state, x / distance, y / distance) / distance;
        return (state.CenterX + x * reach, state.CenterY + y * reach);
    }

    /// <summary>The part of a ring through the centers of two items that lies between them, in radians.</summary>
    private static (double Start, double Sweep, double Radius) AlongRing(State from, State to, double middleX, double middleY, bool clockwise) {
        double x = from.CenterX - middleX, y = from.CenterY - middleY, radius = Math.Sqrt(x * x + y * y);
        if (radius <= 0D) return (0D, 0D, 0D);
        double start = Math.Atan2(y, x), stop = Math.Atan2(to.CenterY - middleY, to.CenterX - middleX), turn = clockwise ? 1D : -1D;
        double whole = (stop - start) * turn;
        while (whole <= 1E-9D) whole += 2D * Math.PI;
        double leave = Cut(from, start, turn), enter = Cut(to, stop, -turn);
        return (start + turn * leave, turn * Math.Max(0D, whole - leave - enter), radius);

        // How far around the ring the edge of an item is from its center.
        double Cut(State item, double angle, double direction) {
            if (IsRound(item)) return 2D * Math.Asin(Math.Min(1D, Math.Min(item.Width, item.Height) / 4D / radius));
            double nearest = Math.PI, left = item.X - middleX, top = item.Y - middleY;
            void Try(double candidate) {
                double distance = ((candidate - angle) * direction % (2D * Math.PI) + 2D * Math.PI) % (2D * Math.PI);
                double pointX = radius * Math.Cos(candidate), pointY = radius * Math.Sin(candidate), slack = radius * 1E-6D;
                if (pointX >= left - slack && pointX <= left + item.Width + slack && pointY >= top - slack && pointY <= top + item.Height + slack) nearest = Math.Min(nearest, distance);
            }
            foreach (double edge in new[] { left, left + item.Width }) {
                if (Math.Abs(edge) > radius) continue;
                Try(Math.Acos(edge / radius));
                Try(-Math.Acos(edge / radius));
            }
            foreach (double edge in new[] { top, top + item.Height }) {
                if (Math.Abs(edge) > radius) continue;
                Try(Math.Asin(edge / radius));
                Try(Math.PI - Math.Asin(edge / radius));
            }
            return nearest;
        }
    }
}
