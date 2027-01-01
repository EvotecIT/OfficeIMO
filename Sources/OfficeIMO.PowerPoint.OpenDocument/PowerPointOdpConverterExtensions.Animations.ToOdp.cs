using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    /// <summary>Writes the animations of one slide. Both formats nest sequences, clicks, groups and effects in the same way.</summary>
    private sealed class OdpAnimationWriter {
        private readonly OdpDocument _document;
        private readonly OdpSlide _target;
        private readonly Dictionary<uint, (PowerPointShape Source, OdpShape Target)> _shapes = new();
        private readonly Func<string> _nextParagraphId;
        private int _converted, _approximated, _lost;
        private string? _trigger;

        internal OdpAnimationWriter(OdpDocument document, OdpSlide target, Func<string> nextParagraphId) { _document = document; _target = target; _nextParagraphId = nextParagraphId; }

        internal void Add(PowerPointShape source, OdpShape target) { if (source.Id is { } id) _shapes[id] = (source, target); }

        internal AnimationOutcome Write(PowerPointSlide source) {
            OfficeXmlNode root = source.PartRef.Root.Child(Presentation, "timing").Child(Presentation, "tnLst").Child(Presentation, "par").Child(Presentation, "cTn");
            if (root.IsNone) return default;
            var result = new XElement(OdfNamespaces.Anim + "par", new XAttribute(OdfNamespaces.Presentation + "node-type", "timing-root"));
            foreach (OfficeXmlNode child in root.Child(Presentation, "childTnLst").Children()) WriteNode(child, result);
            if (result.HasElements) {
                XElement? notes = _target.Element.Element(OdfNamespaces.Presentation + "notes");
                if (notes == null) _target.Element.Add(result); else notes.AddBeforeSelf(result);
                _document.MarkPartDirty("content.xml");
            }
            return new AnimationOutcome(_converted, _approximated, _lost);
        }

        private void WriteNode(OfficeXmlNode node, XElement parent) {
            if (node.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) node = PowerPointMarkupCompatibility.SelectBranch(node, OfficeOpenXmlFileFormatVersion.Microsoft365);
            if (node.NamespaceId != Presentation) { if (node.Exists) _lost++; return; }
            if (node.LocalName is "par" or "seq" or "excl") WriteContainer(node, parent);
            else if (node.LocalName is "audio" or "video") {
                // This only says how a sound or video plays, which its frame keeps. Any other is the sound of an effect.
                OfficeXmlNode media = node.Child(Presentation, "cMediaNode");
                if (!_shapes.ContainsKey(media.Child(Presentation, "tgtEl").Child(Presentation, "spTgt").UInt32Attribute("spid") ?? 0U)) _lost++;
                // It usually waits for a click or an animation that plays it. The frame cannot name another start.
                else if (media.Child(Presentation, "cTn").Child(Presentation, "stCondLst").Children(Presentation, "cond").ToList().Any(static start => start.Attribute("delay") != "indefinite" || start.Attribute("evt") != null)) _approximated++;
            } else WriteAction(node, parent);
        }

        private void WriteContainer(OfficeXmlNode node, XElement parent) {
            OfficeXmlNode time = node.Child(Presentation, "cTn"), iterate = time.Child(Presentation, "iterate");
            string? type = time.Attribute("nodeType");
            bool interactive = type == "interactiveSeq", letters = iterate.Exists && iterate.Attribute("type") is "lt" or "wd";
            var element = new XElement(OdfNamespaces.Anim + (node.LocalName == "seq" ? "seq" : letters ? "iterate" : "par"));
            if (node.LocalName == "excl") _approximated++;
            string? kind = type switch {
                "mainSeq" => "main-sequence", "interactiveSeq" => "interactive-sequence", "clickEffect" => "on-click", "withEffect" => "with-previous", "afterEffect" => "after-previous", _ => null
            };
            if (kind != null) element.SetAttributeValue(OdfNamespaces.Presentation + "node-type", kind);
            WritePreset(time, element);
            string? outer = _trigger;
            if (interactive) {
                OfficeXmlNode click = time.Child(Presentation, "stCondLst").Child(Presentation, "cond");
                _trigger = ShapeId(click.Child(Presentation, "tgtEl").Child(Presentation, "spTgt"));
                if (_trigger == null) { _lost += CountActions(node); _trigger = outer; return; }
            } else if (parent.Attribute(OdfNamespaces.Presentation + "node-type")?.Value == "interactive-sequence") element.SetAttributeValue(OdfNamespaces.Smil + "begin", _trigger + ".click");
            else WriteBegin(time, element);
            WriteTiming(time, element);
            foreach (OfficeXmlNode child in time.Child(Presentation, "childTnLst").Children()) WriteNode(child, element);
            // What follows an effect, such as dimming the text on the next click.
            _lost += time.Child(Presentation, "subTnLst").Children().Count;
            _trigger = outer;
            if (!element.HasElements) return;
            if (letters) WriteIterate(iterate, element);
            parent.Add(element);
        }

        private static void WritePreset(OfficeXmlNode time, XElement element) {
            string? kind = time.Attribute("presetClass");
            string? odp = AnimationClasses.FirstOrDefault(entry => entry.PowerPoint == kind).Odp;
            if (odp == null) return;
            element.SetAttributeValue(OdfNamespaces.Presentation + "preset-class", odp);
            if (time.Int32Attribute("presetID") is not { } id) return;
            element.SetAttributeValue(OdfNamespaces.Presentation + "preset-id", AnimationPresets.FirstOrDefault(entry => entry.Class == kind && entry.Id == id).Name
                ?? NumberedPreset + id.ToString(CultureInfo.InvariantCulture));
            if (time.Int32Attribute("presetSubtype") is { } direction and not 0) element.SetAttributeValue(OdfNamespaces.Presentation + "preset-sub-type",
                AnimationDirections.FirstOrDefault(entry => entry.PowerPoint == direction).Odp ?? direction.ToString(CultureInfo.InvariantCulture));
        }

        /// <summary>Letters and words that follow one another are an element of their own in ODP, which names the shape again.</summary>
        private void WriteIterate(OfficeXmlNode iterate, XElement element) {
            element.SetAttributeValue(OdfNamespaces.Anim + "iterate-type", iterate.Attribute("type") == "wd" ? "by-word" : "by-letter");
            XElement action = element.Elements().First();
            element.SetAttributeValue(OdfNamespaces.Smil + "targetElement", (string?)action.Attribute(OdfNamespaces.Smil + "targetElement"));
            element.SetAttributeValue(OdfNamespaces.Anim + "sub-item", (string?)action.Attribute(OdfNamespaces.Anim + "sub-item"));
            long length = element.Elements().Select(static child => TryReadAnimationTime((string?)child.Attribute(OdfNamespaces.Smil + "dur"), out long own) ? own : 0L).Max();
            double? interval = (double?)iterate.Child(Presentation, "tmAbs").Int64Attribute("val") ??
                (OfficeDrawingColorTransforms.ParsePercentage(iterate.Child(Presentation, "tmPct").Attribute("val")) is { } share ? length * share / 100000D : (double?)null);
            if (interval is { } wait) element.SetAttributeValue(OdfNamespaces.Anim + "iterate-interval", AnimationNumber(wait / 1000D) + "s");
            if (iterate.BooleanAttribute("backwards") == true) _approximated++;
        }

        private void WriteBegin(OfficeXmlNode time, XElement element) {
            OfficeXmlNode[] conditions = time.Child(Presentation, "stCondLst").Children(Presentation, "cond").ToList().ToArray();
            if (conditions.Length == 0) return;
            // A group that waits for a click, and also starts with the sequence around it, starts without the click.
            string container = time.Parent.Parent.Parent.Attribute("id") ?? string.Empty;
            OfficeXmlNode start = conditions.FirstOrDefault(condition => condition.Attribute("evt") == "onBegin" && condition.Child(Presentation, "tn").Attribute("val") == container);
            if (start.IsNone) {
                start = conditions[0];
                if (conditions.Length > 1 || start.Attribute("evt") is not (null or "onBegin") || start.Child(Presentation, "tn").Exists) _approximated++;
            }
            element.SetAttributeValue(OdfNamespaces.Smil + "begin", Time(start.Attribute("delay") ?? "0"));
        }

        private void WriteTiming(OfficeXmlNode time, XElement element) {
            if (time.Attribute("dur") is { } length) element.SetAttributeValue(OdfNamespaces.Smil + "dur", Time(length));
            if (time.Attribute("fill") is "hold" or "remove" or "freeze" or "transition") element.SetAttributeValue(OdfNamespaces.Smil + "fill", time.Attribute("fill"));
            if (time.Attribute("restart") is "always" or "never" or "whenNotActive") element.SetAttributeValue(OdfNamespaces.Smil + "restart", time.Attribute("restart"));
            if (time.Attribute("repeatCount") is { } repeat) element.SetAttributeValue(OdfNamespaces.Smil + "repeatCount",
                repeat == "indefinite" || !TryReadAnimationNumber(repeat, out double times) ? "indefinite" : AnimationNumber(times / 1000D));
            if (time.Attribute("repeatDur") is { } span) element.SetAttributeValue(OdfNamespaces.Smil + "repeatDur", Time(span));
            if (time.BooleanAttribute("autoRev") == true) element.SetAttributeValue(OdfNamespaces.Smil + "autoReverse", "true");
            foreach ((string name, string odp) in new[] { ("accel", "accelerate"), ("decel", "decelerate") })
                if (OfficeDrawingColorTransforms.ParsePercentage(time.Attribute(name)) is { } share and > 0) element.SetAttributeValue(OdfNamespaces.Smil + odp, AnimationNumber(share / 100000D));
            bool ends = time.Attribute("nodeType") is not ("mainSeq" or "interactiveSeq" or "tmRoot") && time.Child(Presentation, "endCondLst").Exists;
            if (ends || time.Attribute("tmFilter") != null || OfficeDrawingColorTransforms.ParsePercentage(time.Attribute("spd")) is not (null or 100000)) _approximated++;
        }

        private static string Time(string value) => value == "indefinite" || !TryReadAnimationNumber(value, out double milliseconds) ? "indefinite" : AnimationNumber(milliseconds / 1000D) + "s";

        private void WriteAction(OfficeXmlNode node, XElement parent) {
            OfficeXmlNode behavior = node.Child(Presentation, "cBhvr"), time = behavior.Child(Presentation, "cTn");
            string? property = behavior.Child(Presentation, "attrNameLst").Child(Presentation, "attrName").InnerText;
            // A fill is turned on together with its color or kind, and fading to half the opacity is written twice.
            if (node.LocalName == "set" && property == "fill.on" || node.LocalName == "animEffect" && node.Attribute("filter") == "image" && HasOpacity(node)) return;
            XElement? element = behavior.IsNone ? null : CreateAction(node, property);
            List<(string Id, string? Part)>? targets = element == null ? null : ReadTargets(behavior.Child(Presentation, "tgtEl"));
            if (targets == null) { _lost++; return; }
            WriteBegin(time, element!);
            if (element!.Name.LocalName != "command") {
                WriteTiming(time, element);
                if (behavior.Attribute("additive") is "sum" or "repl") element.SetAttributeValue(OdfNamespaces.Smil + "additive", behavior.Attribute("additive") == "sum" ? "sum" : "replace");
                if (behavior.Attribute("accumulate") == "always") element.SetAttributeValue(OdfNamespaces.Smil + "accumulate", "sum");
            }
            foreach ((string id, string? part) in targets) {
                var own = new XElement(element);
                own.SetAttributeValue(OdfNamespaces.Smil + "targetElement", id);
                own.SetAttributeValue(OdfNamespaces.Anim + "sub-item", part);
                parent.Add(own);
            }
            _converted++;
        }

        private static bool HasOpacity(OfficeXmlNode node) => node.Parent.Children(Presentation, "set").ToList()
            .Any(static sibling => sibling.Child(Presentation, "cBhvr").Child(Presentation, "attrNameLst").Child(Presentation, "attrName").InnerText == "style.opacity");

        private XElement? CreateAction(OfficeXmlNode node, string? property) {
            string? name = AnimatedProperties.FirstOrDefault(entry => entry.PowerPoint == property).Odp;
            switch (node.LocalName) {
                case "set": {
                    if (name == null || ReadValue(node.Child(Presentation, "to"), property!) is not { } value) return null;
                    return Create("set", ("attributeName", name), ("to", value));
                }
                case "anim": {
                    if (name == null) return null;
                    XElement result = Create("animate", ("attributeName", name), ("calcMode", node.Attribute("calcmode") == "discrete" ? "discrete" : "linear"));
                    OfficeXmlNode[] steps = node.Child(Presentation, "tavLst").Children(Presentation, "tav").ToList().ToArray();
                    if (steps.Length == 0) {
                        foreach (string part in new[] { "from", "to", "by" })
                            if (node.Attribute(part) is { } value) result.SetAttributeValue(OdfNamespaces.Smil + part, Value(value, property!));
                        return result;
                    }
                    string?[] values = steps.Select(step => ReadValue(step.Child(Presentation, "val"), property!)).ToArray();
                    if (values.Any(static value => value == null || value.IndexOf(';') >= 0)) return null;
                    result.SetAttributeValue(OdfNamespaces.Smil + "values", string.Join(";", values));
                    // Without times the steps are evenly spread.
                    if (steps.All(static step => OfficeDrawingColorTransforms.ParsePercentage(step.Attribute("tm")).HasValue))
                        result.SetAttributeValue(OdfNamespaces.Smil + "keyTimes", string.Join(";", steps.Select(static step => AnimationNumber(OfficeDrawingColorTransforms.ParsePercentage(step.Attribute("tm"))!.Value / 100000D))));
                    string[] formulas = steps.Select(static step => step.Attribute("fmla")).Where(static formula => !string.IsNullOrEmpty(formula)).Distinct().ToArray()!;
                    if (formulas.Length > 1) return null;
                    if (formulas.Length == 1) result.SetAttributeValue(OdfNamespaces.Anim + "formula", ToOdpAnimationFormula(formulas[0]));
                    return result;
                }
                case "animClr": {
                    if (name == null) return null;
                    bool hue = node.Attribute("clrSpc") == "hsl";
                    XElement result = Create("animateColor", ("attributeName", name), ("calcMode", "linear"));
                    result.SetAttributeValue(OdfNamespaces.Anim + "color-interpolation", hue ? "hsl" : "rgb");
                    if (hue) result.SetAttributeValue(OdfNamespaces.Anim + "color-interpolation-direction", node.Attribute("dir") == "ccw" ? "counter-clockwise" : "clockwise");
                    bool any = false;
                    foreach (string part in new[] { "from", "to", "by" }) {
                        OfficeXmlNode color = node.Child(Presentation, part), shift = color.Child(Presentation, "hsl");
                        if (color.IsNone) continue;
                        string? value = shift.Exists ? "hsl(" + AnimationNumber((shift.Int32Attribute("h") ?? 0) / 60000D) + "," + Share(shift, "s") + "%," + Share(shift, "l") + "%)" : ReadColor(color);
                        if (value == null) return null;
                        result.SetAttributeValue(OdfNamespaces.Smil + part, value);
                        any = true;
                    }
                    return any ? result : null;
                }
                case "animEffect": {
                    (string Filter, string Type, string? Subtype, bool Reverse) filter = AnimationFilters.FirstOrDefault(entry => entry.Filter == node.Attribute("filter"));
                    if (filter.Type == null) return null;
                    XElement result = Create("transitionFilter", ("type", filter.Type), ("subtype", filter.Subtype));
                    if (filter.Reverse) result.SetAttributeValue(OdfNamespaces.Smil + "direction", "reverse");
                    if (node.Attribute("transition") is "in" or "out") result.SetAttributeValue(OdfNamespaces.Smil + "mode", node.Attribute("transition"));
                    return result;
                }
                case "animMotion": {
                    string path = (node.Attribute("path") ?? string.Empty).Trim();
                    OfficeXmlNode by = node.Child(Presentation, "by");
                    if (path.EndsWith("E", StringComparison.Ordinal) || path.EndsWith("e", StringComparison.Ordinal) && !path.EndsWith("ne", StringComparison.Ordinal)) path = path.Substring(0, path.Length - 1).TrimEnd();
                    if (path.Length == 0 && by.Exists) path = "M 0 0 L " + AnimationNumber((OfficeDrawingColorTransforms.ParsePercentage(by.Attribute("x")) ?? 0) / 100000D) + " " + AnimationNumber((OfficeDrawingColorTransforms.ParsePercentage(by.Attribute("y")) ?? 0) / 100000D);
                    if (path.Length == 0) return null;
                    if (node.Attribute("rAng") is not (null or "0")) _approximated++;
                    XElement result = Create("animateMotion", ("calcMode", "linear"));
                    result.SetAttributeValue(OdfNamespaces.Svg + "path", path);
                    return result;
                }
                case "animRot": {
                    XElement result = Create("animateTransform", ("attributeName", "rotate"));
                    result.SetAttributeValue(OdfNamespaces.Svg + "type", "rotate");
                    foreach (string part in new[] { "from", "to", "by" })
                        if (node.Int32Attribute(part) is { } angle) result.SetAttributeValue(OdfNamespaces.Smil + part, AnimationNumber(angle / 60000D));
                    return result;
                }
                case "animScale": {
                    XElement result = Create("animateTransform", ("attributeName", "scale"));
                    result.SetAttributeValue(OdfNamespaces.Svg + "type", "scale");
                    foreach (string part in new[] { "from", "to", "by" }) {
                        OfficeXmlNode size = node.Child(Presentation, part);
                        if (size.IsNone) continue;
                        // PowerPoint's share of the size includes the size itself, which ODP adds to.
                        double own = part == "by" ? 1D : 0D;
                        result.SetAttributeValue(OdfNamespaces.Smil + part, AnimationNumber(Scale(size, "x") - own) + "," + AnimationNumber(Scale(size, "y") - own));
                    }
                    return result;
                }
                case "cmd": {
                    string command = node.Attribute("cmd") ?? string.Empty;
                    var result = new XElement(OdfNamespaces.Anim + "command");
                    string? odp = node.Attribute("type") switch {
                        "call" when command.StartsWith("playFrom(", StringComparison.Ordinal) => "play",
                        "call" => command switch { "play" => "play", "togglePause" => "toggle-pause", "stop" => "stop", _ => null },
                        "evt" when command == "onstopaudio" => "stop-audio",
                        "verb" => "verb",
                        _ => null
                    };
                    if (odp == null) return null;
                    result.SetAttributeValue(OdfNamespaces.Anim + "command", odp);
                    if (odp == "verb") Parameter("verb", command);
                    else if (odp == "play" && command.Length > 10) Parameter("media-time", command.Substring(9).TrimEnd(')'));
                    return result;

                    void Parameter(string key, string value) => result.Add(new XElement(OdfNamespaces.Anim + "param", new XAttribute(OdfNamespaces.Anim + "name", key), new XAttribute(OdfNamespaces.Anim + "value", value)));
                }
                default: return null;
            }

            static string Share(OfficeXmlNode shift, string part) => AnimationNumber((OfficeDrawingColorTransforms.ParsePercentage(shift.Attribute(part)) ?? 0) / 1000D);
            static double Scale(OfficeXmlNode size, string axis) => (OfficeDrawingColorTransforms.ParsePercentage(size.Attribute(axis)) ?? 100000) / 100000D;
        }

        private static XElement Create(string name, params (string Name, string? Value)[] attributes) {
            var element = new XElement(OdfNamespaces.Anim + name);
            foreach ((string attribute, string? value) in attributes) element.SetAttributeValue(OdfNamespaces.Smil + attribute, value);
            return element;
        }

        private string? ReadValue(OfficeXmlNode holder, string property) {
            OfficeXmlNode value = holder.FirstChild;
            if (value.Is(Presentation, "clrVal")) return ReadColor(value);
            return value.Attribute("val") is { } text && value.LocalName is "strVal" or "fltVal" or "intVal" or "boolVal" ? Value(text, property) : null;
        }

        private static string Value(string value, string property) => property switch {
            "ppt_x" or "ppt_y" or "ppt_w" or "ppt_h" => ToOdpAnimationFormula(value),
            "stroke.on" => value is "true" or "1" ? "solid" : "none",
            "style.textDecorationUnderline" => value is "true" or "1" ? "solid" : "none",
            _ => value
        };

        private string? ReadColor(OfficeXmlNode holder) => _shapes.Values.Select(static pair => pair.Source).FirstOrDefault()?.ResolveExportColor(holder) is { } color ? OdfColor.Format(color) : null;

        private string? ShapeId(OfficeXmlNode target) {
            if (target.UInt32Attribute("spid") is not { } id || !_shapes.TryGetValue(id, out var shape)) return null;
            string result = shape.Target.EnsureXmlId();
            // Older programs look for the older name.
            shape.Target.Element.SetAttributeValue(OdfNamespaces.Draw + "id", result);
            return result;
        }

        private List<(string, string?)>? ReadTargets(OfficeXmlNode target) {
            OfficeXmlNode shape = target.Child(Presentation, "spTgt"), part = shape.FirstChild;
            if (ShapeId(shape) is not { } id) return null;
            if (part.IsNone) return new List<(string, string?)> { (id, null) };
            if (part.Is(Presentation, "bg")) return new List<(string, string?)> { (id, "background") };
            OfficeXmlNode range = part.Child(Presentation, "pRg");
            (PowerPointShape source, OdpShape written) = _shapes[shape.UInt32Attribute("spid")!.Value];
            if (!part.Is(Presentation, "txEl") || source is not PowerPointTextBox text) return null;
            if (range.IsNone) return part.FirstChild.IsNone ? new List<(string, string?)> { (id, "text") } : null;
            List<OdpParagraph> paragraphs = ReadOdpParagraphs(written.Presentation, written.Element);
            int first = range.Int32Attribute("st") ?? 0, last = range.Int32Attribute("end") ?? first;
            if (paragraphs.Count != text.Paragraphs.Count || first < 0 || last < first || last >= paragraphs.Count) return null;
            return paragraphs.Skip(first).Take(last - first + 1).Select(paragraph => (ParagraphId(paragraph.Element), (string?)"text")).ToList();
        }

        private string ParagraphId(XElement paragraph) {
            if ((string?)paragraph.Attribute(XNamespace.Xml + "id") is { Length: > 0 } own) return own;
            string id = _nextParagraphId();
            paragraph.SetAttributeValue(XNamespace.Xml + "id", id);
            return id;
        }

        private static int CountActions(OfficeXmlNode node) {
            int count = 0;
            foreach (OfficeXmlNode child in node.Child(Presentation, "cTn").Child(Presentation, "childTnLst").Children()) count += child.LocalName is "par" or "seq" or "excl" ? CountActions(child) : 1;
            return count;
        }
    }
}
