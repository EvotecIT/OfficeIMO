using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    /// <summary>Writes the animations of one slide as PowerPoint nests them: sequences, clicks, groups that follow one another, and effects.</summary>
    private sealed class PowerPointAnimationWriter {
        private static readonly XName NodeType = OdfNamespaces.Presentation + "node-type";
        private readonly OdpDocument _source;
        private readonly PowerPointSlide _target;
        private readonly Dictionary<XElement, PowerPointShape> _shapes = new();
        private readonly Dictionary<string, XElement> _elements = new(StringComparer.Ordinal);
        private readonly HashSet<uint> _paragraphTargets = new();
        private int _converted, _approximated, _lost;
        private uint _id;

        internal PowerPointAnimationWriter(OdpDocument source, PowerPointSlide target) { _source = source; _target = target; }

        internal void Add(XElement source, PowerPointShape target) => _shapes[source] = target;

        internal AnimationOutcome Write(XElement page) {
            XElement[] roots = page.Elements().Where(static element => element.Name == OdfNamespaces.Anim + "par" || element.Name == OdfNamespaces.Anim + "seq").ToArray();
            // Actions on the page itself belong to no sequence.
            _lost += page.Elements().Where(static element => element.Name.Namespace == OdfNamespaces.Anim).Except(roots).Sum(CountActions);
            if (roots.Length == 0) return new AnimationOutcome(0, 0, _lost);
            foreach (XElement element in page.DescendantsAndSelf()) {
                if (element.Name.Namespace == OdfNamespaces.Anim) continue;
                foreach (XName name in new[] { XNamespace.Xml + "id", OdfNamespaces.Draw + "id", OdfNamespaces.Text + "id" })
                    if ((string?)element.Attribute(name) is { Length: > 0 } id && !_elements.ContainsKey(id)) _elements.Add(id, element);
            }
            OfficeXmlNode slide = _target.PartRef.Root;
            OfficeXmlNode timing = slide.Child(Presentation, "timing");
            if (timing.IsNone) timing = PowerPointSlide.InsertSlideTiming(slide);
            OfficeXmlNode list = timing.Child(Presentation, "tnLst");
            if (list.IsNone) list = Append(timing, "tnLst");
            _id = PowerPointSlide.MaximumTimingId(slide);
            OfficeXmlNode root = list.Child(Presentation, "par").Child(Presentation, "cTn");
            if (root.IsNone) {
                root = Time(Append(list, "par"));
                root.SetAttribute("dur", "indefinite");
                root.SetAttribute("restart", "never");
                root.SetAttribute("nodeType", "tmRoot");
            }
            OfficeXmlNode children = root.Child(Presentation, "childTnLst");
            if (children.IsNone) children = Append(root, "childTnLst");
            OfficeXmlNode media = children.FirstChild;
            foreach (XElement child in roots.SelectMany(static element => element.Name.LocalName == "seq" ? new[] { element } : element.Elements())) {
                if (child.Name == OdfNamespaces.Anim + "seq") WriteSequence(child, children, media);
                // The transition of the slide, which its page properties also hold.
                else _lost += child.DescendantsAndSelf().Count(element => IsAction(element) && !IsTransition(element));
            }
            if (children.FirstChild.IsNone) timing.Remove();
            else if (_paragraphTargets.Count > 0) {
                OfficeXmlNode builds = Append(timing, "bldLst");
                foreach (uint shape in _paragraphTargets) {
                    OfficeXmlNode build = Append(builds, "bldP");
                    build.SetUInt32Attribute("spid", shape);
                    build.SetInt32Attribute("grpId", 0);
                    build.SetAttribute("build", "p");
                }
            }
            _target.PartRef.MarkEdited();
            return new AnimationOutcome(_converted, _approximated, _lost);

            bool IsTransition(XElement action) => action.AncestorsAndSelf().Select(static group => Smil(group, "targetElement")).FirstOrDefault(static id => id != null) is { } id ? IsPage(id)
                : action.Name.LocalName == "transitionFilter" && action.Ancestors().Select(static group => Smil(group, "begin")).Any(static begin => begin?.EndsWith(".begin", StringComparison.Ordinal) == true);

            bool IsPage(string id) => _elements.TryGetValue(id, out XElement? own) && own == page;
        }

        private static OfficeXmlNode Append(OfficeXmlNode parent, string name) => parent.Append(parent.CreateElement(Presentation, name));

        private OfficeXmlNode Time(OfficeXmlNode parent) {
            OfficeXmlNode time = Append(parent, "cTn");
            time.SetUInt32Attribute("id", ++_id);
            return time;
        }

        private static bool IsAction(XElement element) => element.Name.Namespace == OdfNamespaces.Anim && element.Name.LocalName is not ("par" or "seq" or "iterate" or "param");

        private static int CountActions(XElement element) => element.DescendantsAndSelf().Count(IsAction);

        private static bool IsEffect(XElement element) => IsAction(element) || element.Name.LocalName == "iterate" || element.Elements().Any(IsAction) ||
            (string?)element.Attribute(NodeType) is "on-click" or "with-previous" or "after-previous";

        private void WriteSequence(XElement source, OfficeXmlNode parent, OfficeXmlNode before) {
            string? begin = source.Elements().Select(static child => (string?)child.Attribute(OdfNamespaces.Smil + "begin")).FirstOrDefault(static value => value?.Contains(".click") == true);
            PowerPointShape? trigger = null;
            if (begin != null || (string?)source.Attribute(NodeType) == "interactive-sequence") {
                if (begin == null || !_elements.TryGetValue(begin.Substring(0, begin.IndexOf(".click", StringComparison.Ordinal)), out XElement? clicked) || !_shapes.TryGetValue(clicked, out trigger)) { _lost += CountActions(source); return; }
            }
            OfficeXmlNode sequence = parent.InsertBefore(parent.CreateElement(Presentation, "seq"), before);
            sequence.SetBooleanAttribute("concurrent", true);
            sequence.SetAttribute("nextAc", "seek");
            OfficeXmlNode time = Time(sequence);
            uint id = _id;
            WriteTiming(source, time);
            if (trigger == null) {
                if (time.Attribute("dur") == null) time.SetAttribute("dur", "indefinite");
                time.SetAttribute("nodeType", "mainSeq");
            } else {
                if (time.Attribute("restart") == null) time.SetAttribute("restart", "whenNotActive");
                if (time.Attribute("fill") == null) time.SetAttribute("fill", "hold");
                time.SetAttribute("evtFilter", "cancelBubble");
                time.SetAttribute("nodeType", "interactiveSeq");
                Condition(Append(time, "stCondLst"), "onClick", trigger);
                OfficeXmlNode end = Append(time, "endSync");
                end.SetAttribute("evt", "end");
                end.SetInt32Attribute("delay", 0);
                Append(end, "rtn").SetAttribute("val", "all");
            }
            OfficeXmlNode clicks = Append(time, "childTnLst");
            bool first = true;
            foreach (XElement child in source.Elements().Where(static child => child.Name.Namespace == OdfNamespaces.Anim)) {
                OfficeXmlNode click = Time(Append(clicks, "par"));
                // An effect in place of a click states its timing itself.
                if (!IsEffect(child)) WriteTiming(child, click);
                if (click.Attribute("fill") == null) click.SetAttribute("fill", "hold");
                OfficeXmlNode conditions = Append(click, "stCondLst");
                string? start = (string?)child.Attribute(OdfNamespaces.Smil + "begin");
                bool waits = start is "indefinite" or "next" || (string?)child.Attribute(NodeType) == "on-click" ||
                    start == null && child.Elements().Any(static group => (string?)group.Attribute(OdfNamespaces.Smil + "begin") is "indefinite" or "next");
                if (trigger != null) Delay(conditions, first ? 0 : null);
                else {
                    Delay(conditions, null);
                    if (!waits) {
                        // An effect in place of a click waits itself.
                        OfficeXmlNode automatic = Delay(conditions, !IsEffect(child) && TryReadAnimationTime(start, out long wait) ? wait : 0L);
                        automatic.SetAttribute("evt", "onBegin");
                        Append(automatic, "tn").SetUInt32Attribute("val", id);
                    }
                }
                first = false;
                OfficeXmlNode groups = Append(click, "childTnLst");
                WriteGroups(child, groups);
                if (groups.FirstChild.IsNone) click.Parent.Remove();
            }
            if (clicks.FirstChild.IsNone) { sequence.Remove(); return; }
            if (trigger == null) Condition(Append(sequence, "prevCondLst"), "onPrev", null);
            Condition(Append(sequence, "nextCondLst"), trigger == null ? "onNext" : "onClick", trigger);
        }

        private static OfficeXmlNode Delay(OfficeXmlNode conditions, long? milliseconds) {
            OfficeXmlNode condition = Append(conditions, "cond");
            condition.SetAttribute("delay", milliseconds?.ToString(CultureInfo.InvariantCulture) ?? "indefinite");
            return condition;
        }

        private static void Condition(OfficeXmlNode conditions, string name, PowerPointShape? trigger) {
            OfficeXmlNode condition = Append(conditions, "cond");
            condition.SetAttribute("evt", name);
            condition.SetInt32Attribute("delay", 0);
            OfficeXmlNode target = Append(condition, "tgtEl");
            if (trigger == null) Append(target, "sldTgt"); else Append(target, "spTgt").SetUInt32Attribute("spid", trigger.Id ?? 0U);
        }

        private void WriteGroups(XElement click, OfficeXmlNode parent) {
            // Files with fewer levels put the effect where a click or a group would be.
            if (IsEffect(click)) { WriteGroup(null, new[] { click }, parent); return; }
            XElement[] children = click.Elements().Where(static child => child.Name.Namespace == OdfNamespaces.Anim).ToArray();
            if (children.Any(IsEffect)) WriteGroup(null, children, parent);
            else foreach (XElement group in children) WriteGroup(group, group.Elements().Where(static child => child.Name.Namespace == OdfNamespaces.Anim), parent);
        }

        private void WriteGroup(XElement? group, IEnumerable<XElement> effects, OfficeXmlNode parent) {
            OfficeXmlNode time = Time(Append(parent, "par"));
            if (group != null) WriteTiming(group, time);
            if (time.Attribute("fill") == null) time.SetAttribute("fill", "hold");
            Delay(Append(time, "stCondLst"), TryReadAnimationTime((string?)group?.Attribute(OdfNamespaces.Smil + "begin"), out long wait) ? wait : 0L);
            OfficeXmlNode children = Append(time, "childTnLst");
            bool first = parent.FirstChild == time.Parent;
            foreach (XElement effect in effects) {
                WriteEffect(effect, children, first);
                first = false;
            }
            if (children.FirstChild.IsNone) time.Parent.Remove();
        }

        private void WriteEffect(XElement source, OfficeXmlNode parent, bool first) {
            OfficeXmlNode time = Time(Append(parent, "par"));
            WritePreset(source, time);
            // An action without an effect around it states its length and repetition itself.
            if (!IsAction(source)) WriteTiming(source, time);
            if (time.Attribute("fill") == null) time.SetAttribute("fill", "hold");
            time.SetAttribute("nodeType", (string?)source.Attribute(NodeType) switch {
                "with-previous" => "withEffect", "after-previous" => "afterEffect", "on-click" => "clickEffect", _ => first ? "clickEffect" : "withEffect"
            });
            // The start of an effect with a click of its own is the click.
            Delay(Append(time, "stCondLst"), TryReadAnimationTime((string?)source.Attribute(OdfNamespaces.Smil + "begin"), out long wait) && !IsAction(source) ? wait : 0L);
            if (source.Name.LocalName == "iterate") {
                OfficeXmlNode iterate = Append(time, "iterate");
                iterate.SetAttribute("type", (string?)source.Attribute(OdfNamespaces.Anim + "iterate-type") switch { "by-word" => "wd", "by-paragraph" => "el", _ => "lt" });
                Append(iterate, "tmAbs").SetAttribute("val", TryReadAnimationTime((string?)source.Attribute(OdfNamespaces.Anim + "iterate-interval"), out long interval) ? interval.ToString(CultureInfo.InvariantCulture) : "0");
            }
            OfficeXmlNode actions = Append(time, "childTnLst");
            foreach (XElement action in IsAction(source) ? new[] { source } : source.Elements()) {
                if (!IsAction(action)) { _lost += CountActions(action); continue; }
                OfficeXmlNode written = WriteAction(action, actions);
                if (written.IsNone) { _lost++; continue; }
                _converted++;
                if (written.Descendants(Presentation, "pRg").Count > 0) time.SetInt32Attribute("grpId", 0);
            }
            if (actions.FirstChild.IsNone) time.Parent.Remove();
        }

        private static void WritePreset(XElement source, OfficeXmlNode time) {
            string? name = AnimationClasses.FirstOrDefault(entry => entry.Odp == (string?)source.Attribute(OdfNamespaces.Presentation + "preset-class")).PowerPoint;
            string? preset = (string?)source.Attribute(OdfNamespaces.Presentation + "preset-id");
            if (name == null || preset == null) return;
            int id = AnimationPresets.FirstOrDefault(entry => entry.Class == name && entry.Name == preset).Id;
            if (id == 0 && !(preset.StartsWith(NumberedPreset, StringComparison.Ordinal) && int.TryParse(preset.Substring(NumberedPreset.Length), NumberStyles.None, CultureInfo.InvariantCulture, out id))) return;
            string? direction = (string?)source.Attribute(OdfNamespaces.Presentation + "preset-sub-type");
            int subtype = AnimationDirections.FirstOrDefault(entry => entry.Odp == direction).PowerPoint;
            if (subtype == 0 && !int.TryParse(direction, NumberStyles.None, CultureInfo.InvariantCulture, out subtype)) subtype = 0;
            time.SetInt32Attribute("presetID", id);
            time.SetAttribute("presetClass", name);
            time.SetInt32Attribute("presetSubtype", subtype);
        }

        private void WriteTiming(XElement source, OfficeXmlNode time) {
            string? length = Smil(source, "dur");
            if (length != null) time.SetAttribute("dur", TryReadAnimationTime(length, out long milliseconds) ? Math.Max(1L, milliseconds).ToString(CultureInfo.InvariantCulture) : "indefinite");
            if (Smil(source, "fill") is "hold" or "remove" or "freeze" or "transition") time.SetAttribute("fill", Smil(source, "fill")!);
            if (Smil(source, "restart") is "always" or "never" or "whenNotActive") time.SetAttribute("restart", Smil(source, "restart")!);
            if (Smil(source, "repeatCount") is { } repeat) time.SetAttribute("repeatCount", TryReadAnimationNumber(repeat, out double times) && times * 1000D <= int.MaxValue
                ? Math.Max(0L, (long)Math.Round(times * 1000D)).ToString(CultureInfo.InvariantCulture) : "indefinite");
            if (TryReadAnimationTime(Smil(source, "repeatDur"), out long span)) time.SetAttribute("repeatDur", span.ToString(CultureInfo.InvariantCulture));
            if (Smil(source, "autoReverse") is "true" or "1") time.SetBooleanAttribute("autoRev", true);
            foreach ((string name, string odp) in new[] { ("accel", "accelerate"), ("decel", "decelerate") })
                if (TryReadAnimationNumber(Smil(source, odp), out double share) && share is > 0D and <= 1D) time.SetInt32Attribute(name, (int)Math.Round(share * 100000D));
            if (Smil(source, "end") != null || Smil(source, "begin") is { } begin && begin is not ("indefinite" or "next") && !begin.Contains(".click") && !TryReadAnimationTime(begin, out _)) _approximated++;
        }

        private static string? Smil(XElement element, string name) => (string?)element.Attribute(OdfNamespaces.Smil + name);

        private OfficeXmlNode WriteAction(XElement source, OfficeXmlNode parent) {
            if (!TryReadTarget(source, out uint shape, out string? part, out int paragraph)) return default;
            string? property = AnimatedProperties.FirstOrDefault(entry => entry.Odp == Smil(source, "attributeName")).PowerPoint;
            string name = source.Name.LocalName switch {
                "set" => "set", "animate" => "anim", "animateColor" => "animClr", "animateMotion" => "animMotion", "transitionFilter" => "animEffect", "command" => "cmd",
                "animateTransform" => (string?)source.Attribute(OdfNamespaces.Svg + "type") switch { "rotate" => "animRot", "scale" => "animScale", _ => string.Empty },
                _ => string.Empty
            };
            if (name.Length == 0 || name is "set" or "anim" or "animClr" && property == null) return default;
            OfficeXmlNode action = Append(parent, name);
            OfficeXmlNode behavior = Append(action, "cBhvr"), time = Time(behavior);
            if (Smil(source, "additive") is "sum" or "replace") behavior.SetAttribute("additive", Smil(source, "additive") == "sum" ? "sum" : "repl");
            if (Smil(source, "accumulate") == "sum") behavior.SetAttribute("accumulate", "always");
            WriteTiming(source, time);
            if (time.Attribute("dur") == null) time.SetInt32Attribute("dur", 1);
            if (TryReadAnimationTime(Smil(source, "begin"), out long wait) && wait > 0L || name == "set") Delay(Append(time, "stCondLst"), wait);
            OfficeXmlNode target = Append(Append(behavior, "tgtEl"), "spTgt");
            target.SetUInt32Attribute("spid", shape);
            if (part == "background") Append(target, "bg");
            else if (paragraph >= 0) {
                OfficeXmlNode range = Append(Append(target, "txEl"), "pRg");
                range.SetInt32Attribute("st", paragraph);
                range.SetInt32Attribute("end", paragraph);
                _paragraphTargets.Add(shape);
            } else if (part == "text") Append(target, "txEl");
            foreach (string changed in name switch { "animMotion" => new[] { "ppt_x", "ppt_y" }, "animRot" => new[] { "r" }, "set" or "anim" or "animClr" => new[] { property! }, _ => Array.Empty<string>() }) {
                OfficeXmlNode names = behavior.Child(Presentation, "attrNameLst");
                Append(names.IsNone ? Append(behavior, "attrNameLst") : names, "attrName").SetInnerText(changed);
            }
            if (WriteChange(source, action, name, property)) return action;
            action.Remove();
            return default;
        }

        private bool WriteChange(XElement source, OfficeXmlNode action, string name, string? property) {
            switch (name) {
                case "set": {
                    if (Smil(source, "to") is not { } value) return false;
                    return WriteValue(Append(action, "to"), value, property!);
                }
                case "anim": {
                    action.SetAttribute("calcmode", Smil(source, "calcMode") is null or "discrete" ? "discrete" : "lin");
                    action.SetAttribute("valueType", property is "style.fontFamily" or "style.fontWeight" or "style.fontStyle" ? "str" : "num");
                    string[] values = Smil(source, "values")?.Split(';') ?? Array.Empty<string>();
                    string[] times = Smil(source, "keyTimes")?.Split(';') ?? Array.Empty<string>();
                    if (values.Length == 0) {
                        if (Smil(source, "to") is { } to) values = new[] { Smil(source, "from") ?? Current(property!), to };
                        else if (Smil(source, "by") is { } by) { action.SetAttribute("by", PowerPointValue(by, property!)); return true; }
                        else return false;
                        if (Smil(source, "calcMode") != "discrete") action.SetAttribute("calcmode", "lin");
                    }
                    OfficeXmlNode steps = Append(action, "tavLst");
                    for (int index = 0; index < values.Length; index++) {
                        double place = times.Length == values.Length && TryReadAnimationNumber(times[index], out double own) ? own : values.Length == 1 ? 0D : index / (values.Length - 1D);
                        OfficeXmlNode step = Append(steps, "tav");
                        step.SetInt32Attribute("tm", (int)Math.Round(Math.Min(1D, Math.Max(0D, place)) * 100000D));
                        if (index == 0 && (string?)source.Attribute(OdfNamespaces.Anim + "formula") is { Length: > 0 } formula) step.SetAttribute("fmla", ToPowerPointAnimationFormula(formula));
                        if (!WriteValue(Append(step, "val"), values[index].Trim(), property!)) return false;
                    }
                    return true;
                }
                case "animClr": {
                    bool hue = (string?)source.Attribute(OdfNamespaces.Anim + "color-interpolation") == "hsl";
                    action.SetAttribute("clrSpc", hue ? "hsl" : "rgb");
                    action.SetAttribute("dir", (string?)source.Attribute(OdfNamespaces.Anim + "color-interpolation-direction") == "counter-clockwise" ? "ccw" : "cw");
                    string[] values = Smil(source, "values")?.Split(';') ?? Array.Empty<string>();
                    if (values.Length > 2 || Smil(source, "calcMode") == "discrete") _approximated++;
                    bool any = false;
                    foreach ((string part, string? value) in new[] { ("by", Smil(source, "by")), ("from", Smil(source, "from") ?? (values.Length > 1 ? values[0] : null)), ("to", Smil(source, "to") ?? values.LastOrDefault()) }) {
                        if (value == null) continue;
                        if (!WriteColor(Append(action, part), value.Trim(), change: part == "by")) return false;
                        any = true;
                    }
                    return any;
                }
                case "animEffect": {
                    bool reverse = Smil(source, "direction") == "reverse";
                    string? type = Smil(source, "type"), subtype = Smil(source, "subtype");
                    (string? filter, _, _, bool backwards) = AnimationFilters.Where(entry => entry.Type == type && (subtype == null || entry.Subtype == subtype))
                        .OrderBy(entry => entry.Reverse == reverse ? 0 : 1).FirstOrDefault();
                    if (filter == null) return false;
                    if (backwards != reverse) _approximated++;
                    action.SetAttribute("transition", Smil(source, "mode") == "out" ? "out" : "in");
                    action.SetAttribute("filter", filter);
                    return true;
                }
                case "animMotion": {
                    string? path = (string?)source.Attribute(OdfNamespaces.Svg + "path");
                    if (string.IsNullOrWhiteSpace(path)) return false;
                    action.SetAttribute("origin", "layout");
                    action.SetAttribute("path", path!.Trim() + " E");
                    action.SetAttribute("pathEditMode", "relative");
                    return true;
                }
                case "animRot": {
                    bool any = false;
                    foreach (string part in new[] { "by", "from", "to" })
                        if (TryReadAnimationNumber(Smil(source, part), out double angle) && Math.Abs(angle) < 35000D) { action.SetInt32Attribute(part, (int)Math.Round(angle * 60000D)); any = true; }
                    return any;
                }
                case "animScale": {
                    bool any = false;
                    foreach (string part in new[] { "by", "from", "to" }) {
                        string[]? size = Smil(source, part)?.Trim('(', ')').Split(',');
                        if (size is not { Length: 1 or 2 } || !TryReadAnimationNumber(size[0], out double x) || !TryReadAnimationNumber(size[size.Length - 1], out double y) || Math.Abs(x) > 1000D || Math.Abs(y) > 1000D) continue;
                        double own = part == "by" ? 1D : 0D;
                        OfficeXmlNode element = Append(action, part);
                        element.SetInt32Attribute("x", (int)Math.Round((x + own) * 100000D));
                        element.SetInt32Attribute("y", (int)Math.Round((y + own) * 100000D));
                        any = true;
                    }
                    return any;
                }
                default: {
                    string? parameter = source.Elements(OdfNamespaces.Anim + "param").Select(static item => (string?)item.Attribute(OdfNamespaces.Anim + "value")).FirstOrDefault();
                    (string Type, string Command)? command = (string?)source.Attribute(OdfNamespaces.Anim + "command") switch {
                        "play" => ("call", "playFrom(" + (TryReadAnimationNumber(parameter, out double from) ? AnimationNumber(from) : "0.0") + ")"),
                        "toggle-pause" => ("call", "togglePause"), "stop" => ("call", "stop"), "stop-audio" => ("evt", "onstopaudio"), "verb" => ("verb", parameter ?? "0"), _ => null
                    };
                    if (command is not { } known) return false;
                    action.SetAttribute("type", known.Type);
                    action.SetAttribute("cmd", known.Command);
                    return true;
                }
            }
        }

        private static string Current(string property) => property switch { "ppt_x" => "x", "ppt_y" => "y", "ppt_w" => "width", "ppt_h" => "height", "style.opacity" => "1", _ => "0" };

        private static string PowerPointValue(string value, string property) => property switch {
            "ppt_x" or "ppt_y" or "ppt_w" or "ppt_h" => ToPowerPointAnimationFormula(value),
            "stroke.on" or "style.textDecorationUnderline" => value is "none" or "false" ? "false" : "true",
            _ => value
        };

        private static bool WriteValue(OfficeXmlNode holder, string value, string property) {
            if (property is "ppt_c" or "style.color" or "fillcolor" or "stroke.color") return WriteColor(Append(holder, "clrVal"), value, change: false);
            Append(holder, "strVal").SetAttribute("val", PowerPointValue(value, property));
            return true;
        }

        /// <summary>Writes a color, or how far a color changes.</summary>
        private static bool WriteColor(OfficeXmlNode holder, string value, bool change) {
            if (value.StartsWith("hsl(", StringComparison.Ordinal)) {
                string[] parts = value.Substring(4).TrimEnd(')').Split(',');
                if (parts.Length != 3 || !TryReadAnimationNumber(parts[0], out double h) || !TryReadAnimationNumber(parts[1].TrimEnd('%'), out double s) || !TryReadAnimationNumber(parts[2].TrimEnd('%'), out double l) || Math.Abs(h) > 3600D || Math.Abs(s) > 1000D || Math.Abs(l) > 1000D) return false;
                if (!change) {
                    if (s is < 0D or > 100D || l is < 0D or > 100D) return false;
                    OfficeXmlNode own = holder.Append(holder.CreateElement(Drawing, "hslClr"));
                    own.SetInt32Attribute("hue", (int)Math.Round((h % 360D + 360D) * 60000D) % 21600000);
                    own.SetInt32Attribute("sat", (int)Math.Round(s * 1000D));
                    own.SetInt32Attribute("lum", (int)Math.Round(l * 1000D));
                    return true;
                }
                OfficeXmlNode shift = Append(holder, "hsl");
                shift.SetInt32Attribute("h", (int)Math.Round(h * 60000D));
                shift.SetInt32Attribute("s", (int)Math.Round(s * 1000D));
                shift.SetInt32Attribute("l", (int)Math.Round(l * 1000D));
                return true;
            }
            if (!OdfColor.TryParse(value, out OdfColor parsed)) return false;
            OfficeColor color = parsed;
            if (change) {
                OfficeXmlNode parts = Append(holder, "rgb");
                foreach ((string name, byte part) in new[] { ("r", color.R), ("g", color.G), ("b", color.B) }) parts.SetInt32Attribute(name, (int)Math.Round(part / 255D * 100000D));
                return true;
            }
            holder.Append(holder.CreateElement(Drawing, "srgbClr")).SetAttribute("val", color.R.ToString("X2", CultureInfo.InvariantCulture) + color.G.ToString("X2", CultureInfo.InvariantCulture) + color.B.ToString("X2", CultureInfo.InvariantCulture));
            return true;
        }

        private bool TryReadTarget(XElement source, out uint shape, out string? part, out int paragraph) {
            shape = 0U;
            paragraph = -1;
            part = (string?)source.Attribute(OdfNamespaces.Anim + "sub-item") ?? (source.Parent?.Name.LocalName == "iterate" ? (string?)source.Parent.Attribute(OdfNamespaces.Anim + "sub-item") : null);
            string? id = Smil(source, "targetElement") ?? (source.Parent is { } parent && parent.Name.LocalName == "iterate" ? Smil(parent, "targetElement") : null);
            if (id == null || !_elements.TryGetValue(id, out XElement? element)) return false;
            XElement? owner = element.AncestorsAndSelf().FirstOrDefault(_shapes.ContainsKey);
            if (owner == null || _shapes[owner].Id is not { } number) return false;
            shape = number;
            if (owner == element) return true;
            if (!IsOdpParagraph(element) || _shapes[owner] is not PowerPointTextBox text) return false;
            paragraph = ReadOdpParagraphs(_source, owner).FindIndex(own => own.Element == element);
            return paragraph >= 0 && paragraph < text.Paragraphs.Count;
        }
    }
}
