using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private const int WholeShape = -1;
        private const int ShapeBackground = -2;

        /// <summary>One step of a classic animation: the paragraph it shows, and whether it plays with the step before it.</summary>
        private readonly record struct ClassicStep(int Paragraph, bool WithPrevious);

        /// <summary>
        /// PowerPoint's entrance preset for a classic effect. The numbers, directions and filter names are those of
        /// [MS-PPT] TimeEffectID and TimeEffectBehaviorContainer; the classic directions those of AnimationInfoAtom.
        /// </summary>
        private readonly record struct ClassicPreset(int Id, int Subtype, string? Filter, uint Duration,
            params (string Attribute, string From, string To)[] Properties);

        private static ClassicPreset GetClassicPreset(PowerPointClassicAnimationEffect effect, byte direction) {
            const uint duration = 500U;
            ClassicPreset Filtered(int id, int subtype, string filter) => new(id, subtype, filter, duration);
            switch (effect) {
                case PowerPointClassicAnimationEffect.Random: return new(24, 0, null, duration);
                case PowerPointClassicAnimationEffect.Blinds:
                    return direction == 0 ? Filtered(3, 5, "blinds(vertical)") : Filtered(3, 10, "blinds(horizontal)");
                case PowerPointClassicAnimationEffect.Checker:
                    return direction == 0 ? Filtered(5, 10, "checkerboard(across)") : Filtered(5, 5, "checkerboard(down)");
                // PowerPoint has no covering entrance any more: from a side the shape peeks in, from a corner it flies in.
                case PowerPointClassicAnimationEffect.Cover:
                    return direction <= 3 ? PeekIn(OppositeSide(direction)) : FlyIn(2, StripCorner(direction) ^ 15, duration);
                case PowerPointClassicAnimationEffect.Dissolve: return Filtered(9, 0, "dissolve");
                case PowerPointClassicAnimationEffect.Fade: return Filtered(10, 0, "fade");
                // Uncovering a shape that wasn't there before looks like a wipe.
                case PowerPointClassicAnimationEffect.Pull:
                case PowerPointClassicAnimationEffect.Wipe:
                case PowerPointClassicAnimationEffect.Strips:
                    if (direction <= 3) return Filtered(22, OppositeSide(direction), "wipe(" + WipeSides[direction] + ")");
                    return Filtered(18, StripCorner(direction), "strips(" + StripCorners[direction - 4] + ")");
                case PowerPointClassicAnimationEffect.RandomBars:
                    return direction == 0 ? Filtered(14, 10, "randombar(horizontal)") : Filtered(14, 5, "randombar(vertical)");
                case PowerPointClassicAnimationEffect.Zoom:
                    return direction == 0 ? Filtered(4, 32, "box(out)") : Filtered(4, 16, "box(in)");
                case PowerPointClassicAnimationEffect.Split:
                    return Filtered(16, direction switch { 0 => 42, 1 => 26, 2 => 37, _ => 21 }, "barn(" + SplitDirections[direction] + ")");
                case PowerPointClassicAnimationEffect.Flash:
                    return new(11, 0, null, direction switch { 0 => 500U, 1 => 1000U, _ => 2000U });
                case PowerPointClassicAnimationEffect.Diamond: return Filtered(8, 32, "diamond(out)");
                case PowerPointClassicAnimationEffect.Plus: return Filtered(13, 32, "plus(out)");
                case PowerPointClassicAnimationEffect.Circle: return Filtered(6, 32, "circle(out)");
                case PowerPointClassicAnimationEffect.Wedge: return Filtered(20, 0, "wedge");
                case PowerPointClassicAnimationEffect.Wheel:
                    return Filtered(21, direction, "wheel(" + direction.ToString(CultureInfo.InvariantCulture) + ")");
                case PowerPointClassicAnimationEffect.Fly: return GetClassicFlyPreset(direction);
                default: return new(1, 0, null, 1U);
            }
        }

        private static ClassicPreset GetClassicFlyPreset(byte direction) {
            const uint duration = 500U;
            switch (direction) {
                case <= 7: return FlyIn(2, direction switch { 0 => 8, 1 => 1, 2 => 2, 3 => 4, 4 => 9, 5 => 3, 6 => 12, _ => 6 }, duration);
                case <= 0x0B: return PeekIn(direction switch { 0x08 => 8, 0x09 => 4, 0x0A => 2, _ => 1 });
                case <= 0x0F: return FlyIn(7, direction switch { 0x0C => 8, 0x0D => 1, 0x0E => 2, _ => 4 }, 5000U);
                case 0x10: return Scaled(23, 16, "0");
                case 0x11: return Scaled(23, 272, "2/3*");
                case 0x12: return Scaled(23, 32, "4*");
                case 0x13: return Scaled(23, 288, "4/3*");
                case 0x14: return Scaled(23, 528, "0", ("ppt_x", "0.5", "#ppt_x"), ("ppt_y", "0.5", "#ppt_y"));
                case 0x15: return Scaled(23, 36, "4*", ("ppt_x", "0.5", "#ppt_x"), ("ppt_y", "1+#ppt_h/2", "#ppt_y"));
                case 0x16: return new(17, 10, null, duration, ("ppt_w", "0", "#ppt_w"));
                case 0x17: return new(17, 8, null, duration, ("ppt_x", "#ppt_x-#ppt_w/2", "#ppt_x"), ("ppt_w", "0", "#ppt_w"));
                case 0x18: return new(17, 1, null, duration, ("ppt_y", "#ppt_y-#ppt_h/2", "#ppt_y"), ("ppt_h", "0", "#ppt_h"));
                case 0x19: return new(17, 2, null, duration, ("ppt_x", "#ppt_x+#ppt_w/2", "#ppt_x"), ("ppt_w", "0", "#ppt_w"));
                case 0x1A: return new(17, 4, null, duration, ("ppt_y", "#ppt_y+#ppt_h/2", "#ppt_y"), ("ppt_h", "0", "#ppt_h"));
                // A formula runs from 0 to 1 as $.
                case 0x1B: return new(19, 10, null, 1000U, ("ppt_w", "=", "#ppt_w*sin(2.5*pi*$)"));
                default: return Scaled(15, 0, "0",
                    ("ppt_x", "=", "#ppt_x+(cos(-2*pi*(1-$))*-#ppt_x-sin(-2*pi*(1-$))*(1-#ppt_y))*(1-$)"),
                    ("ppt_y", "=", "#ppt_y+(sin(-2*pi*(1-$))*-#ppt_x+cos(-2*pi*(1-$))*(1-#ppt_y))*(1-$)")) with { Duration = 1000U };
            }
        }

        // Sides are bits: 1 top, 2 right, 4 bottom, 8 left; a corner has two of them.
        private static ClassicPreset FlyIn(int id, int from, uint duration) => new(id, from, null, duration,
            ("ppt_x", (from & 8) != 0 ? "0-#ppt_w/2" : (from & 2) != 0 ? "1+#ppt_w/2" : "#ppt_x", "#ppt_x"),
            ("ppt_y", (from & 1) != 0 ? "0-#ppt_h/2" : (from & 4) != 0 ? "1+#ppt_h/2" : "#ppt_y", "#ppt_y"));

        private static ClassicPreset PeekIn(int from) => from switch {
            8 => new(12, from, "wipe(right)", 500U, ("ppt_x", "#ppt_x-#ppt_w*1.125000", "#ppt_x")),
            1 => new(12, from, "wipe(down)", 500U, ("ppt_y", "#ppt_y-#ppt_h*1.125000", "#ppt_y")),
            2 => new(12, from, "wipe(left)", 500U, ("ppt_x", "#ppt_x+#ppt_w*1.125000", "#ppt_x")),
            _ => new(12, from, "wipe(up)", 500U, ("ppt_y", "#ppt_y+#ppt_h*1.125000", "#ppt_y"))
        };

        private static ClassicPreset Scaled(int id, int subtype, string factor, params (string Attribute, string From, string To)[] more) =>
            new(id, subtype, null, 500U, new[] {
                ("ppt_w", factor == "0" ? "0" : factor + "#ppt_w", "#ppt_w"),
                ("ppt_h", factor == "0" ? "0" : factor + "#ppt_h", "#ppt_h")
            }.Concat(more).ToArray());

        // A classic direction names the side an effect moves to, a preset the side it comes from.
        private static int OppositeSide(byte direction) => direction switch { 0 => 2, 1 => 4, 2 => 8, _ => 1 };
        private static int StripCorner(byte direction) => direction switch { 4 => 9, 5 => 3, 6 => 12, _ => 6 };
        private static readonly string[] WipeSides = { "right", "down", "left", "up" };
        private static readonly string[] StripCorners = { "upLeft", "upRight", "downLeft", "downRight" };
        private static readonly string[] SplitDirections = { "outHorizontal", "inHorizontal", "outVertical", "inVertical" };

        private static bool IsParagraphBuild(PowerPointClassicAnimation animation) => animation.BuildType is
            >= PowerPointClassicAnimationBuildType.ByLevel1Paragraph and <= PowerPointClassicAnimationBuildType.ByLevel5Paragraph;

        /// <summary>The steps of an animation: one for the shape, or one for each paragraph with text.</summary>
        private static List<ClassicStep> PlanClassicSteps(OfficeXmlNode slide, PowerPointClassicAnimation animation) {
            var steps = new List<ClassicStep>();
            if (IsParagraphBuild(animation)) {
                int buildLevel = (byte)animation.BuildType - 1;
                var groups = new List<List<ClassicStep>>();
                int index = 0;
                foreach (OfficeXmlNode paragraph in FindClassicTextShape(slide, animation.ShapeId)
                             .Child(ClassicPresentationNamespace, "txBody").Children(OfficeXmlNamespaces.DrawingML, "p")) {
                    int current = index++;
                    if (string.IsNullOrWhiteSpace(paragraph.InnerText)) continue;
                    int level = (paragraph.Child(OfficeXmlNamespaces.DrawingML, "pPr").Int32Attribute("lvl") ?? 0) + 1;
                    // Paragraphs below the build level come in together with the one above them.
                    bool with = level > buildLevel && groups.Count > 0;
                    if (!with) groups.Add(new List<ClassicStep>());
                    groups[groups.Count - 1].Add(new ClassicStep(current, with));
                }
                if (animation.Reverse) groups.Reverse();
                steps.AddRange(groups.SelectMany(group => group));
                if (steps.Count > 0 && animation.AnimateBackground) steps.Insert(0, new ClassicStep(ShapeBackground, false));
            }
            if (steps.Count == 0) steps.Add(new ClassicStep(WholeShape, false));
            return steps;
        }

        private static OfficeXmlNode FindClassicTextShape(OfficeXmlNode slide, uint shapeId) {
            foreach (OfficeXmlNode shape in slide.Child(ClassicPresentationNamespace, "cSld").ContentDescendants(ClassicPresentationNamespace, "sp")) {
                if (shape.Child(ClassicPresentationNamespace, "nvSpPr").Child(ClassicPresentationNamespace, "cNvPr").UInt32Attribute("id") == shapeId) return shape;
            }
            return default;
        }

        /// <summary>Adds an animation at the end of the main sequence of the slide whose timing is given.</summary>
        private void AppendClassicAnimation(OfficeXmlNode slide, PowerPointClassicAnimation animation,
            IReadOnlyList<ClassicStep> steps, uint delay, ref uint nextId) {
            const int p = ClassicPresentationNamespace;
            ClassicPreset preset = GetClassicPreset(animation.Effect, animation.Direction);
            bool byParagraph = steps[0].Paragraph != WholeShape;
            bool writesBuild = byParagraph || animation.AnimateBackground && FindClassicTextShape(PartRef.Root, animation.ShapeId).Exists;
            foreach (ClassicStep step in steps) {
                var options = new PowerPointTimelineOptions {
                    Start = step.WithPrevious ? PowerPointTimelineStart.WithPrevious
                        : animation.Automatic ? PowerPointTimelineStart.AfterPrevious : PowerPointTimelineStart.OnClick,
                    DelayMilliseconds = delay
                };
                uint firstId = nextId;
                OfficeXmlNode actions = AppendTimelineOwner(slide, options, triggerId: null, ref nextId, ("entr", preset.Id, preset.Subtype));
                OfficeXmlNode owner = actions.Parent;
                if (writesBuild) owner.SetUInt32Attribute("grpId", 0U);
                var ids = new TimingIds(firstId, nextId);
                bool flash = animation.Effect == PowerPointClassicAnimationEffect.Flash;
                OfficeXmlNode shown = AppendSetValue(actions, animation.ShapeId, ids.Next(), "style.visibility", "visible", 0U, flash ? preset.Duration : 1U);
                if (flash) shown.SetAttribute("fill", "remove");
                foreach ((string attribute, string from, string to) in preset.Properties) {
                    AppendPropertyAnimation(actions, animation.ShapeId, preset.Duration, ids.Next(), attribute, from, to);
                }
                if (preset.Filter != null) AppendEffectFilter(actions, animation.ShapeId, preset.Duration, ids.Next(), "in", preset.Filter);
                nextId = ids.Following();

                // Sounds and after-effects belong to the first step that shows something.
                bool sounds = step.Equals(steps[0]) && (animation.StopsSound || HasClassicSound(animation));
                if (sounds || animation.AfterEffect != PowerPointClassicAnimationAfterEffect.None) {
                    AppendClassicSubordinates(AppendTimingChild(owner, "subTnLst"), animation, ReadTimingId(owner) ?? 0U, sounds);
                }
                if (step.Paragraph != WholeShape) {
                    foreach (OfficeXmlNode target in owner.ContentDescendants(p, "spTgt")) {
                        if (step.Paragraph == ShapeBackground) {
                            AppendTimingChild(target, "bg");
                        } else {
                            OfficeXmlNode range = AppendTimingChild(AppendTimingChild(target, "txEl"), "pRg");
                            range.SetInt32Attribute("st", step.Paragraph);
                            range.SetInt32Attribute("end", step.Paragraph);
                        }
                    }
                }
            }
            if (!writesBuild) return;

            OfficeXmlNode timing = slide.Child(p, "timing");
            OfficeXmlNode builds = timing.Child(p, "bldLst");
            if (builds.IsNone) builds = AppendTimingChild(timing, "bldLst");
            OfficeXmlNode build = AppendTimingChild(builds, "bldP");
            build.SetUInt32Attribute("spid", animation.ShapeId);
            build.SetUInt32Attribute("grpId", 0U);
            if (byParagraph) {
                build.SetAttribute("build", "p");
                int level = (byte)animation.BuildType - 1;
                if (level > 1) build.SetInt32Attribute("bldLvl", level);
                if (animation.Reverse) build.SetBooleanAttribute("rev", true);
                if (animation.Automatic) build.SetUInt32Attribute("advAuto", delay);
            }
            if (animation.AnimateBackground) build.SetBooleanAttribute("animBg", true);
        }

        // Actions that follow the effect rather than being part of it: sounds, and what happens to the shape afterwards.
        private static void AppendClassicSubordinates(OfficeXmlNode list, PowerPointClassicAnimation animation, uint effectId, bool sounds) {
            if (sounds && animation.StopsSound) {
                OfficeXmlNode command = AppendTimingChild(list, "cmd");
                command.SetAttribute("type", "evt");
                command.SetAttribute("cmd", "onstopaudio");
                OfficeXmlNode behavior = AppendTimingChild(command, "cBhvr");
                AppendSubordinateTime(behavior, "sameClick", "begin", effectId);
                AppendTimingChild(AppendTimingChild(behavior, "tgtEl"), "sldTgt");
            }
            if (sounds && HasClassicSound(animation)) {
                OfficeXmlNode media = AppendTimingChild(AppendTimingChild(list, "audio"), "cMediaNode");
                OfficeXmlNode time = AppendSubordinateTime(media, "sameClick", "begin", effectId);
                AppendSlideCondition(AppendTimingChild(time, "endCondLst"), "onStopAudio");
                OfficeXmlNode sound = AppendTimingChild(AppendTimingChild(media, "tgtEl"), "sndTgt");
                sound.SetAttribute(OfficeXmlNamespaces.Relationships, "embed", animation.SoundRelationshipId);
                sound.SetAttribute("name", animation.SoundName ?? "Animation Sound");
            }
            if (animation.AfterEffect == PowerPointClassicAnimationAfterEffect.None) return;

            bool dim = animation.AfterEffect == PowerPointClassicAnimationAfterEffect.Dim;
            bool atOnce = animation.AfterEffect == PowerPointClassicAnimationAfterEffect.HideImmediately;
            OfficeXmlNode action = AppendTimingChild(list, dim ? "animClr" : "set");
            if (dim) {
                action.SetAttribute("clrSpc", "rgb");
                action.SetAttribute("dir", "cw");
            }
            OfficeXmlNode change = AppendTimingChild(action, "cBhvr");
            if (!atOnce) change.SetAttribute("override", "childStyle");
            OfficeXmlNode changeTime = AppendSubordinateTime(change, atOnce ? "sameClick" : "nextClick", atOnce ? "end" : null, effectId);
            changeTime.SetUInt32Attribute("dur", 1U);
            changeTime.SetAttribute("fill", "hold");
            changeTime.SetBooleanAttribute("afterEffect", true);
            AppendTimingChild(AppendTimingChild(change, "tgtEl"), "spTgt").SetUInt32Attribute("spid", animation.ShapeId);
            AppendTimingChild(AppendTimingChild(change, "attrNameLst"), "attrName").SetInnerText(dim ? "ppt_c" : "style.visibility");
            OfficeXmlNode to = AppendTimingChild(action, "to");
            if (dim) AppendClassicDimColor(to, animation.RawDimColor);
            else AppendTimingChild(to, "strVal").SetAttribute("val", "hidden");
        }

        private static OfficeXmlNode AppendSubordinateTime(OfficeXmlNode parent, string relation, string? trigger, uint effectId) {
            OfficeXmlNode time = AppendTimingChild(parent, "cTn");
            time.SetBooleanAttribute("display", false);
            time.SetAttribute("masterRel", relation);
            if (trigger != null) {
                OfficeXmlNode condition = AppendTimingChild(AppendTimingChild(time, "stCondLst"), "cond");
                condition.SetAttribute("evt", trigger);
                condition.SetInt32Attribute("delay", 0);
                AppendTimingChild(condition, "tn").SetUInt32Attribute("val", effectId);
            }
            return time;
        }

        /// <summary>Whether the timing holds nothing but these animations as this version writes them.</summary>
        private bool HasOnlyWrittenClassicTiming(OfficeXmlNode timing, IReadOnlyList<PowerPointClassicAnimation> animations) {
            OfficeXmlNode expected = PartRef.Root.CreateElement(ClassicPresentationNamespace, "sld");
            uint nextId = 1U;
            foreach (PowerPointClassicAnimation animation in animations) {
                List<ClassicStep> steps = FindClassicSteps(timing, animation).Select(found => found.Step).ToList();
                if (steps.Count == 0) return false;
                AppendClassicAnimation(expected, animation, steps, 0U, ref nextId);
            }
            return DescribeTiming(expected.Child(ClassicPresentationNamespace, "timing")) == DescribeTiming(timing);
        }

        /// <summary>The effects of one animation as this version writes them, outside the slide.</summary>
        private List<OfficeXmlNode> CreateClassicEffects(PowerPointClassicAnimation animation, IReadOnlyList<ClassicStep> steps, uint firstId) {
            OfficeXmlNode slide = PartRef.Root.CreateElement(ClassicPresentationNamespace, "sld");
            AppendClassicAnimation(slide, animation, steps, ClassicDelay(animation, steps.Count), ref firstId);
            return FindClassicSteps(slide.Child(ClassicPresentationNamespace, "timing"), animation).ConvertAll(item => item.Effect);
        }

        private static List<(OfficeXmlNode Effect, ClassicStep Step)> FindClassicSteps(OfficeXmlNode timing, PowerPointClassicAnimation animation) {
            const int p = ClassicPresentationNamespace;
            int preset = GetClassicPreset(animation.Effect, animation.Direction).Id;
            var result = new List<(OfficeXmlNode, ClassicStep)>();
            foreach (OfficeXmlNode time in TimingNodesNamed(timing, "cTn")) {
                if (time.Attribute("presetClass") != "entr" || time.Int32Attribute("presetID") != preset || !time.Parent.Is(p, "par")) continue;
                OfficeXmlNode target = TimingNodesNamed(time, "spTgt").FirstOrDefault();
                if (!TryReadClassicShapeId(target, out uint shapeId) || shapeId != animation.ShapeId) continue;
                int paragraph = target.Child(p, "bg").Exists ? ShapeBackground
                    : target.Child(p, "txEl").Child(p, "pRg").Int32Attribute("st") ?? WholeShape;
                result.Add((time.Parent, new ClassicStep(paragraph, time.Attribute("nodeType") == "withEffect")));
            }
            return result;
        }

        // The longest delays are shortened when many of them would pass the longest time a timeline holds.
        private static uint ClassicDelay(PowerPointClassicAnimation animation, int effects) =>
            animation.Automatic ? (uint)Math.Min(animation.DelayMilliseconds, int.MaxValue / Math.Max(1, effects)) : 0U;

        // What a timing node says, without identifiers, durations and offsets, which PowerPoint may change when it saves.
        private static string DescribeTiming(OfficeXmlNode node) {
            var text = new StringBuilder();
            Describe(node);
            return text.ToString();

            void Describe(OfficeXmlNode current) {
                if (current.IsNone) {
                    text.Append('!');
                    return;
                }
                text.Append('<').Append(current.NamespaceId.ToString(CultureInfo.InvariantCulture)).Append(':').Append(current.LocalName);
                foreach (OfficeXmlAttribute attribute in current.Attributes().OrderBy(item => item.LocalName, StringComparer.Ordinal)) {
                    string value = attribute.Value switch { "true" => "1", "false" => "0", var other => other };
                    if (attribute.LocalName is "id" || attribute.LocalName is "dur" or "delay" or "advAuto" && value != "indefinite"
                        || attribute.LocalName == "val" && current.LocalName == "tn"
                        || attribute.LocalName is "animBg" or "rev" && value == "0"
                        || attribute.LocalName == "build" && value == "whole" || attribute.LocalName == "bldLvl" && value == "1") continue;
                    text.Append(' ').Append(attribute.LocalName).Append('=').Append(value);
                }
                text.Append('>');
                if (current.LocalName == "attrName") text.Append(current.InnerText);
                else foreach (OfficeXmlNode child in ClassicChildren(current)) Describe(child);
                text.Append("</>");
            }
        }
    }
}
