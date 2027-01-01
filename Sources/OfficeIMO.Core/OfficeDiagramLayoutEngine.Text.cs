using System.Xml.Linq;

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeDiagramLayoutEngine {
    private const double MinimumFontSize = 5D;
    // Office sets the text of the items below an item smaller, and all lines at nine tenths of the usual distance.
    private const double LowerLevelSize = 0.78D;
    private const double LineHeight = 1.0986D;
    // A word that only just fits by our widths would be broken in Office.
    private const double WidthMargin = 1.002D;
    // What a margin without a constraint is, as a share of the size of the text.
    private const double MissingMargin = 0.56D;
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>The text of a shape, and what the rules allow one after another to make it fit.</summary>
    private sealed class Label {
        internal Label(State state, List<OfficeDiagramLayoutParagraph> paragraphs) => (State, Paragraphs) = (state, paragraphs);
        internal State State { get; }
        internal List<OfficeDiagramLayoutParagraph> Paragraphs { get; }
        // The smallest size of the text and how tall or wide the shape may get, as a share of its other side or a length.
        internal List<(double Smallest, double? Share, double Tallest, double? Wide)> Steps { get; } = new();
        internal double Largest { get; set; }
        // Once the text is as small as one rule allows, the next one starts from that size.
        // Both are the sizes of its group.
        internal double LargestAt(int step) => (step <= 0 || Steps.Count < 2 ? Largest : Steps[Math.Min(step, Steps.Count - 1) - 1].Smallest) / State.FontScale;
        internal double SmallestAt(int step) => (Steps.Count == 0 ? Largest : Steps[step < 0 ? Steps.Count - 1 : Math.Min(step, Steps.Count - 1)].Smallest) / State.FontScale;
        internal object Group { get; set; } = new();
    }

    private const int AllSteps = -1;

    private OfficeTextMeasurer? _measurer;
    private OfficeTrueTypeFont? _font, _replacement;
    private readonly bool _drawn;

    private void FitText() {
        var labels = new List<Label>();
        foreach (OfficeDiagramLayoutNode node in _nodes) {
            if (node.Presented.Count == 0 || node.Algorithm is "sp" or "conn" || node.Algorithm != "tx" && !HasShape(node)) continue;
            int level = node.Presented.Min(point => point.Depth), first = node.Parameter("stBulletLvl", "2") == "1" ? 1 : 0;
            var paragraphs = node.Presented.Where(point => point.IsItem).SelectMany(point => Text(point).Select(text => new OfficeDiagramLayoutParagraph(point, text.Paragraph, text.Text, first + point.Depth - level))).ToList();
            if (paragraphs.All(paragraph => paragraph.Text.Length == 0)) continue;
            var label = new Label(_states[node], paragraphs);
            labels.Add(label);
            _labels.Add(label.State, label);
        }
        Arrange();
        if (labels.Count == 0) return;
        foreach (Label label in labels) {
            label.Largest = Math.Max(1D, Math.Min(400D, Get(label.State, "primFontSz")));
            label.Group = label.State.FontGroup;
            if (label.State.Node.Presentation?.Attribute("custT")?.Value is "1" or "true" && label.Paragraphs.SelectMany(paragraph => paragraph.Element.Descendants(A + "rPr")).Select(run => OfficeDiagramNumber.Read(run.Attribute("sz"))).FirstOrDefault(size => size != null) is { } given) {
                // A text whose size was set keeps it, and the others don't follow it.
                label.Largest = Math.Max(1D, Math.Min(400D, given / 100D));
                label.State.KeepFontSize();
                label.Group = label.State.FontGroup;
                continue;
            }
            ReadRules(label);
        }
        // The rule for one text of a size also counts for the others.
        foreach (var together in labels.GroupBy(label => label.State.FontGroup)) {
            Label? ruled = together.FirstOrDefault(label => label.Group != label.State.FontGroup);
            if (ruled != null) foreach (Label label in together) label.Group = ruled.Group;
        }
        // Shapes that share a size keep it also where one of them has no text.
        ILookup<object, State> sharing = _states.Values.ToLookup(state => state.FontGroup);
        List<List<Label>> groups = labels.GroupBy(label => label.Group).Select(group => group.ToList()).ToList();
        void SetSize(List<Label> group, double size, int step) {
            foreach (List<Label> together in groups) {
                if (group != labels && group != together) continue;
                double own = Math.Min(together.Min(member => member.LargestAt(step)), Math.Max(size, together.Min(member => member.SmallestAt(step))));
                foreach (object shared in together.Select(label => label.State.FontGroup).Distinct())
                    foreach (State state in sharing[shared]) state.FontSize = own * state.FontScale;
            }
        }
        int step = 0, steps = labels.Max(label => label.Steps.Count);
        bool changesSizes = labels.Any(label => label.Steps.Any(step => step.Share != null || step.Wide != null || step.Tallest > 0D)) || _states.Values.Any(state => state.FollowsText.Any(type => !IsFont(type) && !type.EndsWith("Marg", StringComparison.Ordinal)));
        if (!changesSizes) {
            foreach (List<Label> group in groups) SetSize(group, Search(group, size => group.All(label => Fits(label, size * label.State.FontScale)), AllSteps), AllSteps);
            ApplyFontLimits(labels, sharing);
        } else {
            // The sizes of the shapes depend on the text, so everything is placed again for each size that is tried.
            Dictionary<State, (double Width, double Height)>? least = null;
            bool Placed() {
                Grow(labels, step);
                least ??= _states.Values.ToDictionary(state => state, state => (state.ShrinkWidth, state.ShrinkHeight));
                return _states.Values.All(state => state.ShrinkWidth > least[state].Width * 0.999D && state.ShrinkHeight > least[state].Height * 0.999D)
                    && labels.All(label => Fits(label, label.State.FontSize));
            }
            bool FitsAt(List<Label> group, double size, int at) {
                SetSize(group, size, at);
                step = at;
                return Placed();
            }
            FitsAt(labels, 1D, int.MaxValue);
            step = 0;
            while (step < steps - 1 && !FitsAt(labels, 1D, step)) step++;
            double common = Search(labels, size => FitsAt(labels, size, step), step);
            SetSize(labels, common, step);
            // The other texts may be larger than the one that is hardest to fit.
            if (groups.Count is > 1 and <= 4) foreach (List<Label> group in groups) {
                SetSize(group, Search(group, size => FitsAt(group, size, step), step, common), step);
            }
            bool fitted = Placed();
            if (!ApplyFontLimits(labels, sharing) || Placed() || !fitted) return;
            // The shapes have followed their texts and no longer fit. All texts get smaller together, which keeps the limits.
            List<State> texts = sharing.SelectMany(shared => shared).Where(state => state.FontSize > 0D && !state.KeepsFontSize).ToList();
            for (int fit = 0; fit < MaximumFits && texts.All(state => state.FontSize > 1D); fit++) {
                foreach (State state in texts) state.FontSize = Math.Max(1D, state.FontSize * 0.95D);
                if (Placed()) break;
            }
        }
    }

    /// <summary>Applies the limits between the sizes of texts, which count for all texts of the same group. False when they already hold.</summary>
    private bool ApplyFontLimits(List<Label> labels, ILookup<object, State> sharing) {
        var limits = _fontLimits.Where(limit => limit.Factor > 0D && limit.Target.FontSize > 0D && limit.Reference.FontSize > 0D && limit.Target.FontGroup != limit.Reference.FontGroup
            && !limit.Target.KeepsFontSize && !limit.Reference.KeepsFontSize).Distinct().ToList();
        if (limits.Count == 0) return false;
        bool resized = false;
        ILookup<object, Label> texts = labels.ToLookup(label => label.State.FontGroup);
        void SetSize(State one, double size) {
            foreach (State state in sharing[one.FontGroup]) {
                _model.Charge(1);
                resized = true;
                state.FontSize = Math.Max(1D, size / one.FontScale * state.FontScale);
            }
        }
        // Every step makes a text smaller, so the order of the limits doesn't matter.
        void Lower(bool upperOnly) {
            for (int pass = 0; pass < MaximumPasses; pass++) {
                bool changed = false;
                foreach (var limit in limits) {
                    _model.Charge(1);
                    double most = limit.Reference.FontSize * limit.Factor;
                    if (limit.Upper ? limit.Target.FontSize <= Math.Max(1D, most) + 1E-6D : upperOnly || limit.Target.FontSize >= most - 1E-6D) continue;
                    if (limit.Upper) SetSize(limit.Target, most);
                    else SetSize(limit.Reference, limit.Target.FontSize / limit.Factor);
                    changed = true;
                }
                if (!changed) return;
            }
        }
        Lower(upperOnly: true);
        // A text that is too small grows as far as it fits. After that the larger one gives way.
        foreach (var limit in limits.Where(limit => !limit.Upper)) {
            double size = limit.Target.FontSize, needed = limit.Reference.FontSize * limit.Factor;
            while (size < needed - 1E-6D) {
                double next = Math.Min(needed, Math.Floor(size) + 1D);
                if (!texts[limit.Target.FontGroup].All(label => Fits(label, next / limit.Target.FontScale * label.State.FontScale))) break;
                size = next;
            }
            if (size > limit.Target.FontSize) SetSize(limit.Target, size);
        }
        Lower(upperOnly: false);
        return resized;
    }

    // The largest whole size that fits.
    private static double Search(List<Label> labels, Func<double, bool> fits, int step, double known = 0D) {
        double largest = Math.Floor(labels.Max(label => label.LargestAt(step)));
        double smallest = Math.Max(known, labels.Min(label => label.SmallestAt(step)));
        smallest = Math.Min(largest, Math.Max(1D, Math.Floor(smallest)));
        while (smallest < largest) {
            double middle = Math.Ceiling((smallest + largest) / 2D);
            if (fits(middle)) smallest = middle;
            else largest = middle - 1D;
        }
        return smallest;
    }

    private void ReadRules(Label label) {
        OfficeDiagramLayoutNode node = label.State.Node;
        double smallest = label.Largest, tallest = 0D;
        double? share = null, wide = null;
        void Read(XElement rule) {
            string? type = (string?)rule.Attribute("type");
            double? value = OfficeDiagramNumber.Read(rule.Attribute("val")), factor = OfficeDiagramNumber.Read(rule.Attribute("fact"));
            if (type is "primFontSz" or "secFontSz") smallest = Math.Min(smallest, Math.Max(1D, value ?? 1D));
            else if (type == "h" && (string?)rule.Attribute("val") == "INF") tallest = double.MaxValue;
            else if (type == "h" && value != null) tallest = Math.Max(tallest, value.Value);
            else if (type == "h" && factor != null) share = Math.Max(share ?? 0D, factor.Value);
            else if (type == "w" && factor != null) wide = Math.Max(wide ?? 0D, factor.Value);
            else return;
            label.Steps.Add((smallest, share, tallest, wide));
        }
        _model.Charge(node.Rules.Count);
        foreach (XElement rule in node.Rules) if (((string?)rule.Attribute("for") ?? "self") == "self") Read(rule);
        foreach (OfficeDiagramLayoutNode above in Ancestors(node)) {
            foreach (XElement rule in above.Rules) {
                _model.Charge(1 + (rule.Attribute("ptType") == null ? 0 : node.Presented.Count));
                if ((string?)rule.Attribute("type") is not ("primFontSz" or "secFontSz") || (string?)rule.Attribute("for") is not { } scope || scope != "des" && (scope != "ch" || node.Parent != above)
                    || !IsNamed(node, rule, "forName", "ptType")) continue;
                Read(rule);
                // A rule for several shapes makes the text of all of them smaller.
                label.Group = rule;
            }
        }
    }

    /// <summary>Places everything and makes the shapes taller whose rules let them grow with their text.</summary>
    private void Grow(List<Label> labels, int step) {
        foreach (State state in _states.Values) (state.Grown, state.GrownWidth) = (0D, 0D);
        for (int pass = 0; pass < 4; pass++) {
            Arrange();
            bool changed = false;
            var same = new Dictionary<XElement, double>();
            void Keep(XElement? together, double length) {
                if (together != null) same[together] = Math.Max(length, same.TryGetValue(together, out double most) ? most : 0D);
            }
            foreach (Label label in labels) {
                if (label.Steps.Count == 0) continue;
                (_, double? share, double tallest, double? wide) = label.Steps[Math.Min(step, label.Steps.Count - 1)];
                double limit = Math.Min(label.State.HeightLimit, Math.Max(tallest, share == null ? 0D : share.Value * label.State.Width));
                double needed = NeededHeight(label, label.State.FontSize) / PointsPerMillimeter;
                if (wide != null && needed > label.State.Height + 1E-6D && Widen(label, wide.Value) is { } width) {
                    label.State.GrownWidth = width;
                    Keep(label.State.SameWidth, width);
                    changed = true;
                    continue;
                }
                needed = Math.Min(limit, needed);
                // No height helps where a word is too long.
                if (needed > 1E6D || needed <= label.State.Height + 1E-6D) continue;
                // Shapes grow in steps of a part of the height they have without the text.
                double part = label.State.Grown > 0D ? 0D : label.State.Height / 32D;
                label.State.Grown = part > 0D ? Math.Min(limit, Math.Ceiling(needed / part - 1E-6D) * part) : needed;
                Keep(label.State.SameHeight, label.State.Grown);
                changed = true;
            }
            if (!changed) return;
            if (same.Count > 0) foreach (State state in _states.Values) {
                if (state.SameHeight != null && same.TryGetValue(state.SameHeight, out double height)) state.Grown = Math.Max(state.Grown, height);
                if (state.SameWidth != null && same.TryGetValue(state.SameWidth, out double width)) state.GrownWidth = Math.Max(state.GrownWidth, width);
            }
        }
        Arrange();
    }

    // The smallest width up to a share of the height at which the text fits.
    private double? Widen(Label label, double share) {
        State state = label.State;
        double kept = state.PlacedWidth, narrow = kept;
        string reference = (string?)state.Node.Constraints.LastOrDefault(constraint => (string?)constraint.Attribute("type") == "w" && constraint.Attribute("refType") != null)?.Attribute("refType") ?? "h";
        double wide = share * Get(state, reference);
        if (wide <= narrow) return null;
        try {
            state.PlacedWidth = wide;
            if (!Fits(label, state.FontSize)) return null;
            for (int step = 0; step < 12; step++) {
                state.PlacedWidth = (narrow + wide) / 2D;
                if (Fits(label, state.FontSize)) wide = state.PlacedWidth;
                else narrow = state.PlacedWidth;
            }
            return wide;
        } finally {
            state.PlacedWidth = kept;
        }
    }

    private static IEnumerable<OfficeDiagramLayoutNode> Ancestors(OfficeDiagramLayoutNode node) {
        for (OfficeDiagramLayoutNode? above = node.Parent; above != null; above = above.Parent) yield return above;
    }

    // Many shapes can show the same item. Its text is read once, and every shape that repeats it counts.
    private IEnumerable<(XElement Paragraph, string Text)> Text(OfficeDiagramPoint point) {
        if (!_texts.TryGetValue(point, out List<(XElement Paragraph, string Text, int Work)>? paragraphs)) {
            _texts.Add(point, paragraphs = (point.Element.Element(OfficeDiagramModel.Dgm + "t")?.Elements(A + "p") ?? Enumerable.Empty<XElement>()).Select(paragraph =>
                (paragraph, string.Concat(paragraph.Descendants().Select(run => run.Name == A + "t" ? run.Value : run.Name == A + "br" ? "\n" : string.Empty)),
                    paragraph.ToString(SaveOptions.DisableFormatting).Length / 8 + 1)).ToList());
        }
        foreach ((XElement paragraph, string text, int work) in paragraphs) {
            _model.Charge(work);
            yield return (paragraph, text);
        }
    }

    private double Measure(string? text, double size) {
        if (_measurer == null) {
            _measurer = OfficeTextMeasurer.Create(new OfficeFontInfo(_fontFamily, MaximumFontSize));
            _font = OfficeTrueTypeFont.LoadFontFamilyOrNull(_fontFamily);
            if (_font == null && _drawn) _replacement = OfficeTrueTypeFont.LoadFontFamilyOrNull(null);
        }
        // Without the font the widths are an estimate.
        if (_font != null) return string.IsNullOrEmpty(text) ? 0D : _font.Measure(text!, size) * WidthMargin;
        double estimate = _measurer.MeasureWidth(text, _measurer.DefaultStyle) * OfficeTextMeasurer.PointsPerInch / OfficeTextMeasurer.DefaultDpi * size / MaximumFontSize;
        return _replacement == null || string.IsNullOrEmpty(text) ? estimate : Math.Max(estimate, _replacement.Measure(text!, size) * WidthMargin);
    }

    // What a constraint makes as large as the first level isn't smaller.
    private static double SecondSize(State state, double size) => state.Decided.ContainsKey("secFontSz") ? size : Math.Max(1D, Math.Round(size * LowerLevelSize));

    /// <summary>Whether the text of a shape fits at a size without breaking a word.</summary>
    private bool Fits(Label label, double size) => NeededHeight(label, size) <= label.State.Height * PointsPerMillimeter + 0.05D;

    /// <summary>How tall a shape has to be for its text at a size, or no number where a word is too long for it.</summary>
    private double NeededHeight(Label label, double size) {
        State state = label.State;
        _model.Charge(state.Node.Constraints.Count);
        (_, _, double width, double height, _) = TextArea(state);
        (width, height) = (width * PointsPerMillimeter, height * PointsPerMillimeter);
        double kept = state.FontSize;
        // The margins follow the size of the text.
        state.FontSize = size;
        width -= Margin(state, "lMarg") + Margin(state, "rMarg");
        // What the shape needs around its text also counts.
        double used = state.Height * PointsPerMillimeter - height + Margin(state, "tMarg") + Margin(state, "bMarg");
        state.FontSize = kept;
        double lower = SecondSize(state, size), spacing = 0D;
        double lowerSpace = OfficeDiagramNumber.TryRead(state.Node.Parameter("lnSpAfChP", string.Empty), out double percent) ? percent / 100D : 0.15D;
        foreach (OfficeDiagramLayoutParagraph paragraph in label.Paragraphs) {
            (string text, int level) = (paragraph.Text, paragraph.Level);
            double own = level == 0 ? size : lower, room = width - (level == 0 ? 0D : Indent(own) * level);
            _model.Charge(text.Length / 8 + 1);
            if (room <= 0D || text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Any(word => Measure(word, own) > room)) return double.PositiveInfinity;
            try {
                used += spacing + OfficeTextLayoutEngine.WrapLines(text, own, room, Measure).Count * LineHeight * own;
            } catch (InvalidDataException) {
                return double.PositiveInfinity;
            }
            spacing = own * 1.4D * (level == 0 ? 0.35D : lowerSpace);
        }
        return used;
    }

    // Bullets stand on a grid of a sixteenth of an inch, five of them at most.
    internal static double Indent(double size) => 4.5D * (size < 12D ? 1D : size < 16D ? 2D : size < 20D ? 3D : size < 28D ? 4D : 5D);

    internal double Margin(OfficeDiagramLayoutNode node, string type) => Margin(_states[node], type);

    private double Margin(State state, string type, int depth = 0) {
        XElement? own = state.Node.Constraints.LastOrDefault(constraint => (string?)constraint.Attribute("type") == type && ((string?)constraint.Attribute("for") ?? "self") == "self");
        if (own == null) return state.Decided.ContainsKey(type) || state.Values.ContainsKey(type) ? Math.Max(0D, Offset(state, type)) : state.FontSize * MissingMargin;
        double factor = OfficeDiagramNumber.Read(own.Attribute("fact")) ?? 1D;
        return Math.Max(0D, (string?)own.Attribute("refType") switch {
            null or "none" => OfficeDiagramNumber.Read(own.Attribute("val")) ?? 0D,
            "primFontSz" when ((string?)own.Attribute("refFor") ?? "self") == "self" => state.FontSize * factor,
            "secFontSz" when ((string?)own.Attribute("refFor") ?? "self") == "self" => SecondSize(state, state.FontSize) * factor,
            { } other when depth < 4 && other.EndsWith("Marg", StringComparison.Ordinal) && ((string?)own.Attribute("refFor") ?? "self") == "self" => Margin(state, other, depth + 1) * factor,
            _ => Offset(state, type)
        });
    }

    /// <summary>The rectangle of a shape's text without its margins, and how far that is turned on top of the shape so that it stands upright.</summary>
    private static (double X, double Y, double Width, double Height, double Turn) TextArea(State state) {
        double own = OfficeDiagramNumber.Read(state.Node.Shape?.Attribute("rot")) ?? 0D, rotation = own + state.Rotation;
        (double width, double height) = Unturned(state.Width, state.Height, own);
        (double left, double top, double right, double bottom) = Insets(state, width, height);
        // The middle of the text goes around the middle of the shape.
        double x = (left - right) / 2D, y = (top - bottom) / 2D, cos = Math.Cos(rotation * Math.PI / 180D), sin = Math.Sin(rotation * Math.PI / 180D);
        double centerX = state.CenterX + x * cos - y * sin, centerY = state.CenterY + x * sin + y * cos;
        (width, height) = (Math.Max(0D, width - left - right), Math.Max(0D, height - top - bottom));
        double quarters = state.Node.Parameter("autoTxRot", "upr") == "none" ? 0D : Math.Round(rotation / 90D, MidpointRounding.AwayFromZero);
        if (quarters % 2D != 0D) (width, height) = (height, width);
        return (centerX - width / 2D, centerY - height / 2D, width, height, -quarters * 90D);
    }

    private static (double Left, double Top, double Right, double Bottom) Insets(State state, double width, double height) {
        double smaller = Math.Min(width, height);
        switch ((string?)state.Node.Shape?.Attribute("type")) {
            case "ellipse": return (width * 0.14645D, height * 0.14645D, width * 0.14645D, height * 0.14645D);
            case "roundRect":
                double corner = smaller * Adjustment(state, 1, 0.16667D) * 0.29289D;
                return (corner, corner, corner, corner);
            case "round2SameRect":
                double upper = smaller * Math.Min(0.5D, Adjustment(state, 1, 0.16667D)) * 0.29289D, lower = smaller * Math.Min(0.5D, Adjustment(state, 2, 0D)) * 0.29289D;
                return (Math.Max(upper, lower), upper, Math.Max(upper, lower), lower);
            case "trapezoid":
                double slope = state.Adjustments != null && state.Adjustments.TryGetValue("adj", out double given) ? given / 100000D : Adjustment(state, 1, 0.25D);
                double narrow = width > 0D ? Math.Min(1D, smaller * slope / (width / 2D)) : 0D;
                return (width / 3D * narrow, height / 3D * narrow, width / 3D * narrow, 0D);
            case "nonIsoscelesTrapezoid":
                double AdjustmentOf(string name) => state.Adjustments != null && state.Adjustments.TryGetValue(name, out double value) ? value / 100000D * smaller : 0D;
                return (AdjustmentOf("adj1"), 0D, AdjustmentOf("adj2"), 0D);
            case "chevron":
                double tip = smaller * Adjustment(state, 1, 0.5D);
                return (tip, 0D, tip, 0D);
            case "upArrowCallout": return (0D, height - height * Adjustment(state, 4, 0.64977D), 0D, 0D);
            case "downArrowCallout": return (0D, 0D, 0D, height - height * Adjustment(state, 4, 0.64977D));
            case "flowChartManualOperation": return (width / 5D, 0D, width / 5D, 0D);
            // The text of an arrow reaches into the head as far as that is as wide as the shaft.
            case "upArrow":
                double post = Adjustment(state, 1, 0.5D), point = smaller * Adjustment(state, 2, 0.5D);
                return (width * (1D - post) / 2D, point * post, width * (1D - post) / 2D, 0D);
            case "gear9": return (width * 0.201D, height * 0.234D, width * 0.201D, height * 0.252D);
            case "gear6": return (width * 0.2517D, height * 0.2533D, width * 0.2517D, height * 0.2533D);
            case "homePlate": return (0D, 0D, smaller * Adjustment(state, 1, 0.5D) / 2D, 0D);
            case "downArrow":
                double shaft = Adjustment(state, 1, 0.5D);
                return (width * (1D - shaft) / 2D, 0D, width * (1D - shaft) / 2D, smaller * Adjustment(state, 2, 0.5D) * shaft);
            case "rightArrow":
                double bar = Adjustment(state, 1, 0.5D);
                return (0D, height * (1D - bar) / 2D, smaller * Adjustment(state, 2, 0.5D) * bar, height * (1D - bar) / 2D);
            default: return (0D, 0D, 0D, 0D);
        }
    }

    private static double Adjustment(State state, int index, double missing) {
        foreach (XElement adjustment in state.Node.Shape?.Element(OfficeDiagramModel.Dgm + "adjLst")?.Elements(OfficeDiagramModel.Dgm + "adj") ?? Enumerable.Empty<XElement>())
            if ((string?)adjustment.Attribute("idx") == index.ToString(System.Globalization.CultureInfo.InvariantCulture)
                && OfficeDiagramNumber.Read(adjustment.Attribute("val")) is { } value) return Math.Max(0D, Math.Min(1D, value));
        return missing;
    }
}
