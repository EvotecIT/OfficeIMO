using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>Exit effects PowerPoint lists under Animations &gt; Exit.</summary>
    public enum PowerPointExitEffect {
        /// <summary>The shape disappears at once.</summary>
        Disappear,
        /// <summary>The shape fades out.</summary>
        Fade,
        /// <summary>The shape wipes out downwards.</summary>
        Wipe,
        /// <summary>The shape dissolves out.</summary>
        Dissolve,
        /// <summary>The shape zooms out to its centre.</summary>
        Zoom
    }

    /// <summary>Emphasis effects PowerPoint lists under Animations &gt; Emphasis.</summary>
    public enum PowerPointEmphasisEffect {
        /// <summary>The shape turns a full circle clockwise.</summary>
        Spin,
        /// <summary>The shape grows to one and a half times its size and stays there.</summary>
        GrowShrink,
        /// <summary>The shape turns half transparent for the effect's duration.</summary>
        Transparency,
        /// <summary>The shape briefly grows and returns to its size.</summary>
        Pulse
    }

    public partial class PowerPointSlide {
        /// <summary>
        /// Adds an exit effect for a shape to the slide's timeline, after the effects already there. The shape stays
        /// hidden once the effect ends. Set <see cref="PowerPointTimelineOptions.Trigger"/> to play it when another
        /// shape is clicked.
        /// </summary>
        public PowerPointTimelineAction AddExitAnimation(PowerPointShape shape, PowerPointExitEffect effect,
            PowerPointTimelineOptions? options = null) {
            (int presetId, int subtype) = effect switch {
                PowerPointExitEffect.Disappear => (1, 0),
                PowerPointExitEffect.Fade => (10, 0),
                PowerPointExitEffect.Wipe => (22, 4),
                PowerPointExitEffect.Dissolve => (9, 0),
                PowerPointExitEffect.Zoom => (53, 16),
                _ => throw new ArgumentOutOfRangeException(nameof(effect))
            };
            return AppendPresetEffect(shape, options, ("exit", presetId, subtype), (actions, shapeId, duration, ids) => {
                if (effect == PowerPointExitEffect.Zoom) {
                    AppendPropertyAnimation(actions, shapeId, duration, ids.Next(), "ppt_w", "#ppt_w", "0");
                    AppendPropertyAnimation(actions, shapeId, duration, ids.Next(), "ppt_h", "#ppt_h", "0");
                    AppendEffectFilter(actions, shapeId, duration, ids.Next(), "out", "fade");
                } else if (effect != PowerPointExitEffect.Disappear) {
                    AppendEffectFilter(actions, shapeId, duration, ids.Next(), "out", effect switch {
                        PowerPointExitEffect.Wipe => "wipe(down)",
                        PowerPointExitEffect.Dissolve => "dissolve",
                        _ => "fade"
                    });
                }
                uint hideAt = effect == PowerPointExitEffect.Disappear ? 0U : duration - 1U;
                AppendSetValue(actions, shapeId, ids.Next(), "style.visibility", "hidden", hideAt, 1U);
            }, effect == PowerPointExitEffect.Disappear ? 1U : null);
        }

        /// <summary>
        /// Adds an emphasis effect for a shape to the slide's timeline, after the effects already there. Set
        /// <see cref="PowerPointTimelineOptions.Trigger"/> to play it when another shape is clicked.
        /// </summary>
        public PowerPointTimelineAction AddEmphasisAnimation(PowerPointShape shape, PowerPointEmphasisEffect effect,
            PowerPointTimelineOptions? options = null) {
            (int presetId, int subtype) = effect switch {
                PowerPointEmphasisEffect.Spin => (8, 0),
                PowerPointEmphasisEffect.GrowShrink => (6, 0),
                PowerPointEmphasisEffect.Transparency => (9, 0),
                PowerPointEmphasisEffect.Pulse => (26, 0),
                _ => throw new ArgumentOutOfRangeException(nameof(effect))
            };
            return AppendPresetEffect(shape, options, ("emph", presetId, subtype), (actions, shapeId, duration, ids) => {
                switch (effect) {
                    case PowerPointEmphasisEffect.Spin: {
                        OfficeXmlNode rotation = AppendTimingChild(actions, "animRot");
                        rotation.SetInt32Attribute("by", 21600000);
                        AppendBehavior(rotation, shapeId, duration, ids.Next(), "r");
                        break;
                    }
                    case PowerPointEmphasisEffect.GrowShrink:
                    case PowerPointEmphasisEffect.Pulse: {
                        OfficeXmlNode scale = AppendTimingChild(actions, "animScale");
                        OfficeXmlNode time = AppendBehavior(scale, shapeId, duration, ids.Next(), null);
                        if (effect == PowerPointEmphasisEffect.Pulse) {
                            time.SetUInt32Attribute("dur", HalfRoundedUp(duration));
                            time.SetBooleanAttribute("autoRev", true);
                        }
                        OfficeXmlNode by = AppendTimingChild(scale, "by");
                        int factor = effect == PowerPointEmphasisEffect.Pulse ? 105000 : 150000;
                        by.SetInt32Attribute("x", factor);
                        by.SetInt32Attribute("y", factor);
                        break;
                    }
                    case PowerPointEmphasisEffect.Transparency:
                        // The shape returns to its own opacity when the effect ends, so neither step holds its value.
                        AppendSetValue(actions, shapeId, ids.Next(), "style.opacity", "0.5", 0U, duration).SetAttribute("fill", "remove");
                        OfficeXmlNode filter = AppendEffectFilter(actions, shapeId, duration, ids.Next(), null, "image");
                        filter.SetAttribute("prLst", "opacity: 0.5");
                        filter.Child(TimingNamespace, "cBhvr").Child(TimingNamespace, "cTn").SetAttribute("fill", "remove");
                        break;
                }
            }, null);
        }

        private PowerPointTimelineAction AppendPresetEffect(PowerPointShape shape, PowerPointTimelineOptions? options,
            (string Class, int Id, int Subtype) preset, Action<OfficeXmlNode, uint, uint, TimingIds> write, uint? fixedDuration) {
            uint shapeId = ValidateTimelineTarget(shape);
            PowerPointTimelineOptions resolved = options ?? new PowerPointTimelineOptions();
            ValidateTimelineOptions(resolved);
            uint? triggerId = ValidateTimelineTrigger(resolved);

            PowerPointPartRef part = PartRef;
            PowerPointTimelineAction added = EditTimeline(part.Root, () => {
                uint firstId = GetNextTimingId(part.Root);
                uint nextId = firstId;
                OfficeXmlNode actions = AppendTimelineOwner(part.Root, resolved, triggerId, ref nextId, preset);
                var ids = new TimingIds(firstId, nextId);
                write(actions, shapeId, fixedDuration ?? Math.Max(2U, resolved.DurationMilliseconds), ids);
                // An effect that runs past the longest time the timeline holds is refused with the timing unchanged.
                OfficeXmlNode group = actions.Parent.Parent.Parent.Parent.Parent;
                if (group.Is(TimingNamespace, "par")) _ = GroupLength(group);
                return new PowerPointTimelineAction(firstId, PowerPointDocument.MapAnimationKind(actions.FirstChild.LocalName), shapeId);
            });
            part.MarkEdited();
            return added;
        }

        // Hands out the first action's reserved id, then ids after the timing nodes that hold the effect.
        private sealed class TimingIds {
            private uint? _reserved;
            private uint _next;

            internal TimingIds(uint reserved, uint last) {
                _reserved = reserved;
                _next = last;
            }

            internal uint Next() {
                if (_reserved is uint reserved) {
                    _reserved = null;
                    return reserved;
                }
                return NextTimingId(ref _next);
            }

            /// <summary>The first id after those handed out.</summary>
            internal uint Following() => NextTimingId(ref _next);
        }

        private static OfficeXmlNode AppendBehavior(OfficeXmlNode action, uint shapeId, uint duration, uint id, string? attribute) {
            OfficeXmlNode behavior = AppendTimingChild(action, "cBhvr");
            OfficeXmlNode time = AppendTimingChild(behavior, "cTn");
            time.SetUInt32Attribute("id", id);
            time.SetUInt32Attribute("dur", duration);
            time.SetAttribute("fill", "hold");
            AppendTimingChild(AppendTimingChild(behavior, "tgtEl"), "spTgt").SetUInt32Attribute("spid", shapeId);
            if (attribute != null) AppendTimingChild(AppendTimingChild(behavior, "attrNameLst"), "attrName").SetInnerText(attribute);
            return time;
        }

        private static OfficeXmlNode AppendEffectFilter(OfficeXmlNode actions, uint shapeId, uint duration, uint id, string? transition, string filter) {
            OfficeXmlNode effect = AppendTimingChild(actions, "animEffect");
            if (transition != null) effect.SetAttribute("transition", transition);
            effect.SetAttribute("filter", filter);
            AppendBehavior(effect, shapeId, duration, id, null);
            return effect;
        }

        // An animation from "=" follows the formula given as its end value.
        private static void AppendPropertyAnimation(OfficeXmlNode actions, uint shapeId, uint duration, uint id,
            string attribute, string from, string to) {
            OfficeXmlNode animate = AppendTimingChild(actions, "anim");
            animate.SetAttribute("calcmode", "lin");
            animate.SetAttribute("valueType", "num");
            AppendBehavior(animate, shapeId, duration, id, attribute);
            OfficeXmlNode values = AppendTimingChild(animate, "tavLst");
            bool formula = from == "=";
            foreach ((int time, string value) in new[] { (0, from), (100000, to) }) {
                OfficeXmlNode point = AppendTimingChild(values, "tav");
                point.SetInt32Attribute("tm", time);
                if (formula) {
                    if (time == 0) point.SetAttribute("fmla", to);
                    AppendTimingChild(AppendTimingChild(point, "val"), "fltVal").SetInt32Attribute("val", time == 0 ? 0 : 1);
                    continue;
                }
                AppendTimingChild(AppendTimingChild(point, "val"), "strVal").SetAttribute("val", value);
            }
        }

        private static OfficeXmlNode AppendSetValue(OfficeXmlNode actions, uint shapeId, uint id, string attribute, string value,
            uint delay, uint duration) {
            OfficeXmlNode set = AppendTimingChild(actions, "set");
            OfficeXmlNode behavior = AppendTimingChild(set, "cBhvr");
            OfficeXmlNode time = AppendTimingChild(behavior, "cTn");
            time.SetUInt32Attribute("id", id);
            time.SetUInt32Attribute("dur", duration);
            time.SetAttribute("fill", "hold");
            AppendTimingChild(AppendTimingChild(time, "stCondLst"), "cond").SetUInt32Attribute("delay", delay);
            AppendTimingChild(AppendTimingChild(behavior, "tgtEl"), "spTgt").SetUInt32Attribute("spid", shapeId);
            AppendTimingChild(AppendTimingChild(behavior, "attrNameLst"), "attrName").SetInnerText(attribute);
            AppendTimingChild(AppendTimingChild(set, "to"), "strVal").SetAttribute("val", value);
            return time;
        }
    }
}
