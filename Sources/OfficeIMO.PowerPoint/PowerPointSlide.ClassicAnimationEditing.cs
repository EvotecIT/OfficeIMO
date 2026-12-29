using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        // Versions 4.0 and 4.1 put every effect in a node of its own under the timing root.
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
