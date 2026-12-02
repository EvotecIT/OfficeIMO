using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private static void AppendClassicTiming(OfficeXmlNode timing, OfficeXmlNode nodes, OfficeXmlNode builds) {
            const int p = ClassicPresentationNamespace;
            OfficeXmlNode list = timing.Child(p, "tnLst");
            if (list.IsNone) {
                OfficeXmlNode reference = timing.Child(p, "bldLst");
                list = timing.InsertBefore(timing.CreateElement(p, "tnLst"),
                    reference.Exists ? reference : FindTerminalPresentationExtension(timing));
            }

            OfficeXmlNode root = default;
            foreach (OfficeXmlNode candidate in list.Children(p, "par")) {
                OfficeXmlNode common = candidate.Child(p, "cTn");
                if (common.Attribute("nodeType") != "tmRoot") continue;
                root = common;
                break;
            }
            if (root.IsNone) {
                OfficeXmlNode parallel = list.InsertBefore(list.CreateElement(p, "par"), FindTerminalPresentationExtension(list));
                root = AppendClassicTimingRoot(parallel);
            }

            OfficeXmlNode target = root.Child(p, "childTnLst");
            if (target.IsNone) {
                OfficeXmlNode sublist = root.Child(p, "subTnLst");
                target = root.InsertBefore(root.CreateElement(p, "childTnLst"),
                    sublist.Exists ? sublist : FindTerminalPresentationExtension(root));
            }
            MoveClassicChildren(nodes, target);

            if (builds.IsNone) return;
            OfficeXmlNode targetBuilds = timing.Child(p, "bldLst");
            if (targetBuilds.IsNone) {
                targetBuilds = timing.InsertBefore(timing.CreateElement(p, "bldLst"), FindTerminalPresentationExtension(timing));
            }
            MoveClassicChildren(builds, targetBuilds);
        }

        private static void MoveClassicChildren(OfficeXmlNode source, OfficeXmlNode target) {
            OfficeXmlNode extension = FindTerminalPresentationExtension(target);
            foreach (OfficeXmlNode node in source.Children().ToList()) {
                node.Remove();
                target.InsertBefore(node, extension);
            }
        }

        private static void CheckMixedClassicTimingIds(OfficeXmlNode slide, OfficeXmlNode timing,
            IReadOnlyList<PowerPointClassicAnimation> previous, IReadOnlyList<PowerPointClassicAnimation> replacement) {
            ulong count = CountClassicTimingIds(replacement);
            if (MaximumTimingId(slide) + count <= uint.MaxValue) return;

            // The ids at the top of the range may belong to classic actions the edit will remove.
            byte[] markup = timing.OuterXml();
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
            var staged = new OfficeXmlNode(tree, tree.Root);
            RemoveClassicTimingNodes(staged, previous);
            uint remaining = Math.Max(MaximumTimingId(slide, timing), MaximumTimingId(staged));
            if (remaining + count > uint.MaxValue) throw TimingIdsExhausted();
        }

        private static void RemoveClassicTimingNodes(OfficeXmlNode timing, IReadOnlyList<PowerPointClassicAnimation> animations) {
            const int p = ClassicPresentationNamespace;
            List<OfficeXmlNode> effects = timing.ContentDescendants(p, "animEffect");
            List<OfficeXmlNode> builds = timing.ContentDescendants(p, "bldP");
            foreach (PowerPointClassicAnimation animation in animations.OrderBy(item => item.Order)) {
                OfficeXmlNode effect = effects.FirstOrDefault(candidate => IsClassicTimingEffect(candidate, animation));
                if (effect.Exists) {
                    OfficeXmlNode owner = effect.Parent.AncestorOrSelf(p, "par");
                    effects.Remove(effect);
                    RemoveClassicTimingCompanions(owner, animation);
                    effect.Remove();
                    if (owner.Exists && !TimingNodesNamed(owner, null).Any(IsTimingAction) && HasSafeClassicTimingChildren(owner)) {
                        owner.Remove();
                    }
                }

                OfficeXmlNode build = builds.FirstOrDefault(candidate => IsClassicBuild(candidate, animation));
                if (build.IsNone) continue;
                builds.Remove(build);
                build.Remove();
            }
            foreach (OfficeXmlNode list in timing.ContentDescendants(p, "bldLst")) {
                if (list.FirstChild.IsNone) list.Remove();
            }
        }

        private static bool IsTimingAction(OfficeXmlNode node) =>
            node.LocalName is "anim" or "animClr" or "animEffect" or "animMotion" or "animRot" or "animScale" or "cmd" or "audio" or "video" or "set";

        private static void RemoveClassicTimingCompanions(OfficeXmlNode owner, PowerPointClassicAnimation animation) {
            foreach (OfficeXmlNode node in TimingNodesNamed(owner, null).ToArray()) {
                if (!node.IsInside(owner)) continue;
                bool remove = node.LocalName switch {
                    "set" => IsClassicVisibilityAction(node, animation.ShapeId),
                    "animClr" => IsClassicDimAction(node, animation),
                    "audio" => IsClassicSoundAction(node, animation),
                    "cmd" => IsClassicStopSoundAction(node, animation),
                    _ => false
                };
                if (remove) node.Remove();
            }
        }

        private static bool IsClassicVisibilityAction(OfficeXmlNode setter, uint shapeId) {
            const int p = ClassicPresentationNamespace;
            OfficeXmlNode to = setter.Child(p, "to");
            string? value = to.Child(p, "strVal").Attribute("val");
            return setter.Children().Count == 2 && to.Children().Count == 1 &&
                IsClassicShapeBehavior(setter.Child(p, "cBhvr"), shapeId, "style.visibility") &&
                (string.Equals(value, "visible", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(value, "hidden", StringComparison.OrdinalIgnoreCase));
        }

        private static bool IsClassicTimingEffect(OfficeXmlNode effect, PowerPointClassicAnimation animation) {
            const int p = ClassicPresentationNamespace;
            OfficeXmlNode effectTime = effect.Child(p, "cBhvr").Child(p, "cTn");
            OfficeXmlNode target = TimingNodesNamed(effect, "spTgt").FirstOrDefault();
            OfficeXmlNode ownerTime = effect.Parent.AncestorOrSelf(p, "par").Child(p, "cTn");
            OfficeXmlNode start = ownerTime.Child(p, "stCondLst").Child(p, "cond");
            bool startMatches = animation.Automatic
                ? start.Attribute("evt") == null && start.Attribute("delay") == animation.DelayMilliseconds.ToString(CultureInfo.InvariantCulture)
                : start.Attribute("evt") == "onClick";
            return target.Attribute("spid") == animation.ShapeId.ToString(CultureInfo.InvariantCulture)
                && effect.Attribute("transition") == "in" && effect.Attribute("filter") == GetClassicAnimationFilter(animation.Effect, animation.Direction)
                && effectTime.Attribute("dur") == "500" && effectTime.Attribute("fill") == "hold" && effectTime.Attribute("presetClass") == "entr"
                && effectTime.Int32Attribute("presetID") == (int)(byte)animation.Effect
                && effectTime.Int32Attribute("presetSubtype") == animation.Direction
                && effectTime.BooleanAttribute("autoRev") == animation.Reverse
                && effectTime.BooleanAttribute("afterEffect") == (animation.AfterEffect != PowerPointClassicAnimationAfterEffect.None)
                && ownerTime.Attribute("dur") == "indefinite" && ownerTime.Attribute("fill") == "hold"
                && ownerTime.Attribute("nodeType") == (animation.Automatic ? "afterEffect" : "clickEffect") && startMatches;
        }

        private static bool IsClassicBuild(OfficeXmlNode build, PowerPointClassicAnimation animation) {
            if (build.Attribute("spid") != animation.ShapeId.ToString(CultureInfo.InvariantCulture) || build.UInt32Attribute("grpId") != 0U) return false;
            if (animation.BuildType is >= PowerPointClassicAnimationBuildType.ByLevel1Paragraph
                and <= PowerPointClassicAnimationBuildType.ByLevel5Paragraph) {
                return build.Attribute("build") == "p" &&
                    build.UInt32Attribute("bldLvl") == unchecked((uint)((byte)animation.BuildType - 1)) &&
                    build.BooleanAttribute("animBg") == animation.AnimateBackground &&
                    build.BooleanAttribute("rev") == animation.Reverse &&
                    build.Attribute("advAuto") == (animation.Automatic ? animation.DelayMilliseconds.ToString(CultureInfo.InvariantCulture) : null);
            }
            return animation.BuildType == PowerPointClassicAnimationBuildType.AsOneObject &&
                build.Attribute("build") == "whole" && build.BooleanAttribute("animBg") == animation.AnimateBackground;
        }
    }
}
