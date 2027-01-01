using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>Start behavior for an authored timeline action.</summary>
    public enum PowerPointTimelineStart {
        /// <summary>Starts on the next click.</summary>
        OnClick,
        /// <summary>Starts automatically after the previous action.</summary>
        AfterPrevious,
        /// <summary>Starts with the previous action.</summary>
        WithPrevious
    }

    /// <summary>Common settings for incremental timeline authoring.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class PowerPointTimelineOptions {
        /// <summary>Action duration in milliseconds.</summary>
        public uint DurationMilliseconds { get; set; } = 500U;
        /// <summary>Delay in milliseconds.</summary>
        public uint DelayMilliseconds { get; set; }
        /// <summary>Start behavior.</summary>
        public PowerPointTimelineStart Start { get; set; } = PowerPointTimelineStart.OnClick;
        /// <summary>
        /// A shape on the same slide whose click starts the action (a trigger), instead of the slide's click sequence.
        /// Each <see cref="PowerPointTimelineStart.OnClick"/> action with the same trigger plays on the next click of it.
        /// </summary>
        [PowerForge.Fluent.NoFluent]
        public PowerPointShape? Trigger { get; set; }

        [PowerForge.Fluent.FluentMutator]
        internal void SetTrigger(PowerPointShape? value) => Trigger = value;
    }

    /// <summary>Stable handle for one typed timing action.</summary>
    public sealed class PowerPointTimelineAction {
        internal PowerPointTimelineAction(uint timingId,
            PowerPointAnimationKind kind, uint shapeId) {
            TimingId = timingId;
            Kind = kind;
            ShapeId = shapeId;
        }
        /// <summary>Native common timing-node identifier.</summary>
        public uint TimingId { get; }
        /// <summary>Typed action family.</summary>
        public PowerPointAnimationKind Kind { get; }
        /// <summary>Target shape identifier.</summary>
        public uint ShapeId { get; }
    }

    public partial class PowerPointSlide {
        private const int TimingNamespace = OfficeXmlNamespaces.PresentationML;
        private const int TimingCompatibilityNamespace = OfficeXmlNamespaces.MarkupCompatibility;

        /// <summary>Adds a native motion-path action without replacing the existing timeline.</summary>
        public PowerPointTimelineAction AddMotionAnimation(PowerPointShape shape,
            string path, PowerPointTimelineOptions? options = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            uint shapeId = ValidateTimelineTarget(shape);
            (OfficeXmlNode action, uint id) = AppendTimelineAction(shapeId, "animMotion", options, ("path", 0, 0), "ppt_x", "ppt_y");
            action.SetAttribute("origin", "layout");
            action.SetAttribute("path", path);
            action.SetAttribute("pathEditMode", "relative");
            return new PowerPointTimelineAction(id, PowerPointAnimationKind.AnimateMotion, shapeId);
        }

        /// <summary>Adds a native rotation action without replacing the existing timeline.</summary>
        public PowerPointTimelineAction AddRotationAnimation(PowerPointShape shape,
            double degrees, PowerPointTimelineOptions? options = null) {
            if (double.IsNaN(degrees) || double.IsInfinity(degrees)) throw new ArgumentOutOfRangeException(nameof(degrees));
            uint shapeId = ValidateTimelineTarget(shape);
            int angle = checked((int)Math.Round(degrees * 60000D));
            (OfficeXmlNode action, uint id) = AppendTimelineAction(shapeId, "animRot", options, ("emph", 8, 0), "r");
            action.SetInt32Attribute("by", angle);
            return new PowerPointTimelineAction(id, PowerPointAnimationKind.AnimateRotation, shapeId);
        }

        /// <summary>Adds a native command action targeted at a shape.</summary>
        public PowerPointTimelineAction AddCommandAnimation(PowerPointShape shape,
            string command, PowerPointTimelineOptions? options = null) =>
            AddCommandAnimation(shape, command, PowerPointAnimationCommand.Event, options);

        /// <summary>Adds a native command action of the requested command type.</summary>
        public PowerPointTimelineAction AddCommandAnimation(PowerPointShape shape,
            string command, PowerPointAnimationCommand type,
            PowerPointTimelineOptions? options = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(command);
            uint shapeId = ValidateTimelineTarget(shape);
            string commandType = type.ToOpenXmlToken();
            // Playing, pausing and stopping media are effects of their own in PowerPoint.
            (string Class, int Id, int Subtype)? effect = type != PowerPointAnimationCommand.Call ? null : ("mediacall",
                command.StartsWith("playFrom", StringComparison.OrdinalIgnoreCase) ? 1
                    : command.StartsWith("togglePause", StringComparison.OrdinalIgnoreCase) ? 2
                    : command.StartsWith("stop", StringComparison.OrdinalIgnoreCase) ? 3 : 0, 0);
            (OfficeXmlNode action, uint id) = AppendTimelineAction(shapeId, "cmd", options, effect);
            action.SetAttribute("type", commandType);
            action.SetAttribute("cmd", command);
            return new PowerPointTimelineAction(id, PowerPointAnimationKind.Command, shapeId);
        }

        /// <summary>Changes duration on any typed or imported action with a common timing id.</summary>
        public bool SetAnimationDuration(uint timingId, uint durationMilliseconds) {
            PowerPointPartRef part = PartRef;
            OfficeXmlNode node = FindUniqueCommonTimeNode(part.Root, timingId);
            if (node.IsNone) return false;
            EditTimeline(part.Root, () => {
                uint? previous = node.UInt32Attribute("dur");
                // An action that plays forwards and back, as a pulse does, swings for half the duration each way.
                node.SetUInt32Attribute("dur", node.BooleanAttribute("autoRev") == true ? HalfRoundedUp(durationMilliseconds) : durationMilliseconds);
                if (previous is uint old) RetimePresetEffect(node, old, durationMilliseconds);
                ReflowAfterPreviousGroups(ClickGroupOf(node));
                return true;
            });
            part.MarkEdited();
            return true;
        }

        /// <summary>
        /// Removes exactly one typed action by common timing id. Unrelated siblings and
        /// unmodeled producer sequences are retained. An id of any action inside an exit or emphasis
        /// effect removes the whole effect, with the sequence groups it leaves empty.
        /// </summary>
        public bool RemoveAnimation(uint timingId) {
            PowerPointPartRef part = PartRef;
            OfficeXmlNode node = FindUniqueCommonTimeNode(part.Root, timingId);
            OfficeXmlNode behavior = node.Parent;
            OfficeXmlNode action = behavior.Parent;
            OfficeXmlNode clickGroup = ClickGroupOf(node);
            if (RemovePresetEffect(action)) {
                ReflowAfterPreviousGroups(clickGroup);
                part.MarkEdited();
                return true;
            }
            if (!behavior.Is(TimingNamespace, "cBhvr") || action.NamespaceId != TimingNamespace ||
                action.LocalName is not ("animMotion" or "animRot" or "cmd")) return false;
            OfficeXmlNode actionList = action.Parent;
            OfficeXmlNode common = actionList.Parent;
            OfficeXmlNode owner = common.Parent;
            RemoveTimingNode(action);
            if (actionList.Is(TimingNamespace, "childTnLst") && actionList.FirstChild.IsNone &&
                actionList.Tree?.HasTrailingMarkup(actionList.Node) != true) {
                if (common.Is(TimingNamespace, "cTn") && owner.Is(TimingNamespace, "par") &&
                    owner.FirstChild == common && owner.LastChild == common &&
                    HasOnlyTimelineOwnerChildren(common, actionList)) {
                    RemoveWithEmptyGroups(owner);
                } else {
                    RemoveTimingNode(actionList);
                }
            }
            ReflowAfterPreviousGroups(clickGroup);
            part.MarkEdited();
            return true;
        }

        // The other parts of an exit or emphasis effect follow a new duration: its other actions of the same length,
        // a pulse's half-length swing, and the step that hides the shape as an exit effect ends.
        private static void RetimePresetEffect(OfficeXmlNode changed, uint previous, uint duration) {
            OfficeXmlNode owner = changed.Parent.Parent.Parent.Parent;
            if (!owner.Is(TimingNamespace, "cTn") || owner.Attribute("presetClass") is not ("exit" or "emph")) return;
            // The hide step sits one millisecond before the end, on a duration of at least 2 ms.
            uint fixedDuration = Math.Max(2U, duration), previousFixed = Math.Max(2U, previous);
            foreach (OfficeXmlNode node in TimingNodesNamed(owner.Child(TimingNamespace, "childTnLst"), "cTn")) {
                if (node == changed) continue;
                OfficeXmlNode condition = node.Child(TimingNamespace, "stCondLst").Child(TimingNamespace, "cond");
                if (node.BooleanAttribute("autoRev") == true && node.UInt32Attribute("dur") == HalfRoundedUp(previous)) {
                    node.SetUInt32Attribute("dur", HalfRoundedUp(duration));
                } else if (node.UInt32Attribute("dur") == previous && condition.UInt32Attribute("delay") is null or 0U) {
                    node.SetUInt32Attribute("dur", duration);
                }
                if (condition.UInt32Attribute("delay") == previousFixed - 1U) {
                    condition.SetUInt32Attribute("delay", fixedDuration - 1U);
                }
            }
        }

        internal static uint HalfRoundedUp(uint duration) => duration / 2U + duration % 2U;

        // Runs a timeline edit as one change: when it fails part way, for want of timing ids or because an offset
        // would pass the longest time a timeline holds, the slide's timing is put back as it was.
        private static T EditTimeline<T>(OfficeXmlNode slide, Func<T> edit) {
            OfficeXmlNode timing = slide.Child(TimingNamespace, "timing");
            OfficeXmlNode backup = timing.Exists ? timing.Clone(preserveMarkup: true) : default;
            int version = slide.Tree?.Version ?? 0;
            try {
                return edit();
            } catch (Exception exception) when (exception is OverflowException or InvalidOperationException) {
                // Edits add to the timing and never remove it, so the copy takes the place of the edited timing, or the
                // timing the edit created goes.
                OfficeXmlNode current = slide.Child(TimingNamespace, "timing");
                if ((slide.Tree?.Version ?? 0) != version && current.Exists) {
                    if (backup.Exists) slide.InsertBefore(backup, current);
                    current.Remove();
                }
                if (exception is OverflowException) {
                    throw new ArgumentOutOfRangeException("The animation's timing would pass the longest time a slide timeline can hold.", exception);
                }
                throw;
            }
        }

        // The list of groups inside the main or interactive sequence click group that holds a timing node.
        private static OfficeXmlNode ClickGroupOf(OfficeXmlNode node) {
            for (OfficeXmlNode current = node; current.Exists; current = current.Parent) {
                OfficeXmlNode sequence = current.Parent.Parent;
                if (current.Is(TimingNamespace, "par") && sequence.Is(TimingNamespace, "cTn") &&
                    sequence.Attribute("nodeType") is "mainSeq" or "interactiveSeq") {
                    return current.Child(TimingNamespace, "cTn").Child(TimingNamespace, "childTnLst");
                }
            }
            return default;
        }

        // Groups that start after the previous one keep that dependency through duration changes and removals:
        // each starts where the group before it ends, as PowerPoint lays them out.
        private static void ReflowAfterPreviousGroups(OfficeXmlNode groups) {
            if (groups.IsNone || groups.AncestorOrSelf(TimingNamespace, "timing").IsNone) return;
            OfficeXmlNode previous = default;
            foreach (OfficeXmlNode group in groups.Children(TimingNamespace, "par")) {
                OfficeXmlNode first = group.Child(TimingNamespace, "cTn").Child(TimingNamespace, "childTnLst")
                    .Child(TimingNamespace, "par").Child(TimingNamespace, "cTn");
                OfficeXmlNode condition = group.Child(TimingNamespace, "cTn").Child(TimingNamespace, "stCondLst")
                    .Child(TimingNamespace, "cond");
                if (first.Attribute("nodeType") == "afterEffect" && condition.Exists && condition.Attribute("evt") is null) {
                    uint delay = previous.Exists ? checked(GroupStart(previous) + GroupLength(previous)) : 0U;
                    if (condition.UInt32Attribute("delay") != delay) condition.SetUInt32Attribute("delay", delay);
                }
                previous = group;
            }
        }

        // A root child list must hold at least one timing node, so it goes once its last sequence or action is removed.
        private static void RemoveEmptyRootChildren(OfficeXmlNode list) {
            if (list.Is(TimingNamespace, "childTnLst") && list.FirstChild.IsNone &&
                list.Parent.Attribute("nodeType") == "tmRoot" &&
                list.Tree?.HasTrailingMarkup(list.Node) != true) {
                RemoveTimingNode(list);
            }
        }

        // Removes a whole exit or emphasis effect written by AddExitAnimation or AddEmphasisAnimation, with the
        // trigger groups and sequence that only held it.
        private static bool RemovePresetEffect(OfficeXmlNode action) {
            OfficeXmlNode owner = action.Parent.Parent;
            if (!owner.Is(TimingNamespace, "cTn") || owner.Attribute("presetClass") is not ("exit" or "emph")
                || !owner.Parent.Is(TimingNamespace, "par")) return false;
            // Actions of another producer inside the effect stay, so only the requested action goes.
            foreach (OfficeXmlNode sibling in action.Parent.Children()) {
                if (sibling.NamespaceId != TimingNamespace) return false;
            }
            RemoveWithEmptyGroups(owner.Parent);
            return true;
        }

        // Removes a timing node with the sequence groups and the sequence it leaves empty, since a timing list must hold
        // at least one node.
        private static void RemoveWithEmptyGroups(OfficeXmlNode node) {
            while (true) {
                OfficeXmlNode list = node.Parent;
                RemoveTimingNode(node);
                if (!list.Is(TimingNamespace, "childTnLst") || list.FirstChild.Exists) return;
                OfficeXmlNode time = list.Parent;
                if (time.Attribute("nodeType") is "interactiveSeq" or "mainSeq") {
                    // A sequence that still holds other timing, such as sound in its sub-list, keeps it.
                    if (time.Child(TimingNamespace, "subTnLst").Exists) {
                        RemoveTimingNode(list);
                        return;
                    }
                    OfficeXmlNode rootChildren = time.Parent.Parent;
                    RemoveTimingNode(time.Parent);
                    RemoveEmptyRootChildren(rootChildren);
                    return;
                }
                if (time.Attribute("nodeType") == "tmRoot") {
                    RemoveEmptyRootChildren(list);
                    return;
                }
                if (time.Attribute("nodeType") is not null || !time.Parent.Is(TimingNamespace, "par")) return;
                node = time.Parent;
            }
        }

        private static bool HasOnlyTimelineOwnerChildren(OfficeXmlNode common, OfficeXmlNode actions) {
            if (common.Tree is { } tree &&
                (tree.HasLeadingMarkup(common.Node) || tree.HasTrailingMarkup(common.Parent.Node))) return false;
            foreach (OfficeXmlNode child in common.Children()) {
                if (child != actions && !child.Is(TimingNamespace, "stCondLst")) return false;
            }
            return true;
        }

        private static void RemoveTimingNode(OfficeXmlNode node) {
            if (node.Tree is { } tree) tree.RemoveKeepingAdjacentMarkup(node.Node);
            else node.Remove();
        }

        private uint ValidateTimelineTarget(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);
            if (!ReferenceEquals(shape.OwnerSlide, this) || !IsOnSlide(shape)) throw new ArgumentException("The animation target must belong to this slide.", nameof(shape));
            return shape.Id ?? throw new InvalidOperationException("The animation target has no shape identifier.");
        }

        private (OfficeXmlNode Action, uint Id) AppendTimelineAction(uint shapeId, string actionName,
            PowerPointTimelineOptions? options, (string Class, int Id, int Subtype)? effect, params string[] attributes) {
            PowerPointTimelineOptions resolved = options ?? new PowerPointTimelineOptions();
            ValidateTimelineOptions(resolved);
            uint? triggerId = ValidateTimelineTrigger(resolved);

            PowerPointPartRef part = PartRef;
            (OfficeXmlNode Action, uint Id) result = EditTimeline(part.Root, () => {
                uint actionId = GetNextTimingId(part.Root);
                uint nextId = actionId;
                OfficeXmlNode actions = AppendTimelineOwner(part.Root, resolved, triggerId, ref nextId, effect);
                OfficeXmlNode action = AppendTimingChild(actions, actionName);
                OfficeXmlNode behavior = AppendTimingChild(action, "cBhvr");
                OfficeXmlNode actionTiming = AppendTimingChild(behavior, "cTn");
                actionTiming.SetUInt32Attribute("id", actionId);
                actionTiming.SetUInt32Attribute("dur", resolved.DurationMilliseconds);
                actionTiming.SetAttribute("fill", "hold");
                OfficeXmlNode target = AppendTimingChild(AppendTimingChild(behavior, "tgtEl"), "spTgt");
                target.SetUInt32Attribute("spid", shapeId);
                if (attributes.Length > 0) {
                    OfficeXmlNode names = AppendTimingChild(behavior, "attrNameLst");
                    foreach (string attribute in attributes) AppendTimingChild(names, "attrName").SetInnerText(attribute);
                }
                return (action, actionId);
            });
            part.MarkEdited();
            return result;
        }

        // Adds the timing node that owns one effect and returns its child list. Ids are handed out from nextId + 1 on,
        // since nextId itself is kept for the effect's first action. Effects with a trigger shape go into that shape's
        // interactive sequence; the others are added to the slide's timeline as before.
        private OfficeXmlNode AppendTimelineOwner(OfficeXmlNode slide, PowerPointTimelineOptions resolved, uint? triggerId,
            ref uint nextId, (string Class, int Id, int Subtype)? effect) {
            OfficeXmlNode timing = slide.Child(TimingNamespace, "timing");
            OfficeXmlNode list = timing.Child(TimingNamespace, "tnLst");
            OfficeXmlNode root = default;
            foreach (OfficeXmlNode parallel in list.Children(TimingNamespace, "par")) {
                OfficeXmlNode node = parallel.Child(TimingNamespace, "cTn");
                if (node.Attribute("nodeType") != "tmRoot") continue;
                root = node;
                break;
            }

            if (timing.IsNone) timing = InsertSlideTiming(slide);
            if (list.IsNone) list = AppendTimingChild(timing, "tnLst");
            if (root.IsNone) {
                root = AppendTimingChild(AppendTimingChild(list, "par"), "cTn");
                root.SetUInt32Attribute("id", NextTimingId(ref nextId));
                root.SetAttribute("dur", "indefinite");
                root.SetAttribute("restart", "never");
                root.SetAttribute("nodeType", "tmRoot");
            }

            OfficeXmlNode children = root.Child(TimingNamespace, "childTnLst");
            if (children.IsNone) children = AppendTimingChild(root, "childTnLst");
            // Preset effects join PowerPoint's sequences, so its animation pane lists them; other timeline actions stay
            // directly under the root.
            bool sequenced = triggerId.HasValue || effect.HasValue;
            OfficeXmlNode container = sequenced
                ? SequenceEffectGroup(children, root, triggerId, resolved, ref nextId)
                : children;
            OfficeXmlNode owner = AppendTimingChild(AppendTimingChild(container, "par"), "cTn");
            owner.SetUInt32Attribute("id", NextTimingId(ref nextId));
            if (effect is { } preset) {
                owner.SetInt32Attribute("presetID", preset.Id);
                owner.SetAttribute("presetClass", preset.Class);
                owner.SetInt32Attribute("presetSubtype", preset.Subtype);
                owner.SetAttribute("fill", "hold");
            } else {
                owner.SetAttribute("dur", "indefinite");
                owner.SetAttribute("fill", "hold");
            }
            owner.SetAttribute("nodeType", resolved.Start switch {
                PowerPointTimelineStart.OnClick => "clickEffect",
                PowerPointTimelineStart.WithPrevious => "withEffect",
                _ => "afterEffect"
            });

            OfficeXmlNode condition = AppendTimingChild(AppendTimingChild(owner, "stCondLst"), "cond");
            if (resolved.Start == PowerPointTimelineStart.OnClick && !sequenced) {
                condition.SetAttribute("evt", "onClick");
                AppendTimingChild(AppendTimingChild(condition, "tgtEl"), "sldTgt");
            }
            // In a sequence the groups only place the effect; its own delay stays on the effect.
            condition.SetUInt32Attribute("delay", resolved.DelayMilliseconds);
            OfficeXmlNode actions = AppendTimingChild(owner, "childTnLst");
            return actions;
        }

        private static uint NextTimingId(ref uint nextId) {
            if (nextId == uint.MaxValue) throw TimingIdsExhausted();
            return ++nextId;
        }

        // The group an effect joins, following PowerPoint's sequence layout: the slide's main sequence, or the
        // interactive sequence of the trigger shape. A sequence holds one click group per click, each holding groups
        // that play one after another, each holding effects that play together.
        private static OfficeXmlNode SequenceEffectGroup(OfficeXmlNode rootChildren, OfficeXmlNode root, uint? triggerId,
            PowerPointTimelineOptions resolved, ref uint nextId) {
            OfficeXmlNode sequence = default;
            foreach (OfficeXmlNode candidate in rootChildren.Children(TimingNamespace, "seq")) {
                OfficeXmlNode time = candidate.Child(TimingNamespace, "cTn");
                if (triggerId is uint shape
                        ? time.Attribute("nodeType") == "interactiveSeq" && TriggerShapeId(time) == shape
                        : time.Attribute("nodeType") == "mainSeq") {
                    sequence = time;
                    break;
                }
            }
            if (sequence.IsNone && triggerId is uint trigger) {
                OfficeXmlNode seq = AppendTimingChild(rootChildren, "seq");
                seq.SetBooleanAttribute("concurrent", true);
                seq.SetAttribute("nextAc", "seek");
                sequence = AppendTimingChild(seq, "cTn");
                sequence.SetUInt32Attribute("id", NextTimingId(ref nextId));
                sequence.SetAttribute("restart", "whenNotActive");
                sequence.SetAttribute("fill", "hold");
                sequence.SetAttribute("evtFilter", "cancelBubble");
                sequence.SetAttribute("nodeType", "interactiveSeq");
                AppendTriggerCondition(AppendTimingChild(sequence, "stCondLst"), trigger);
                OfficeXmlNode endSync = AppendTimingChild(sequence, "endSync");
                endSync.SetAttribute("evt", "end");
                endSync.SetInt32Attribute("delay", 0);
                AppendTimingChild(endSync, "rtn").SetAttribute("val", "all");
                AppendTimingChild(sequence, "childTnLst");
                AppendTriggerCondition(AppendTimingChild(seq, "nextCondLst"), trigger);
            } else if (sequence.IsNone) {
                // The main sequence comes first under the root; clicks and the arrow keys step through it.
                OfficeXmlNode seq = rootChildren.InsertBefore(rootChildren.CreateElement(TimingNamespace, "seq"), rootChildren.FirstChild);
                seq.SetBooleanAttribute("concurrent", true);
                seq.SetAttribute("nextAc", "seek");
                sequence = AppendTimingChild(seq, "cTn");
                sequence.SetUInt32Attribute("id", NextTimingId(ref nextId));
                sequence.SetAttribute("dur", "indefinite");
                sequence.SetAttribute("nodeType", "mainSeq");
                AppendTimingChild(sequence, "childTnLst");
                AppendSlideCondition(AppendTimingChild(seq, "prevCondLst"), "onPrev");
                AppendSlideCondition(AppendTimingChild(seq, "nextCondLst"), "onNext");
            }

            OfficeXmlNode clickGroups = sequence.Child(TimingNamespace, "childTnLst");
            OfficeXmlNode clickGroup = clickGroups.LastChild;
            while (clickGroup.Exists && !clickGroup.Is(TimingNamespace, "par")) clickGroup = clickGroup.PreviousSibling;
            OfficeXmlNode afterGroups = clickGroup.Child(TimingNamespace, "cTn").Child(TimingNamespace, "childTnLst");
            if (resolved.Start == PowerPointTimelineStart.OnClick || afterGroups.IsNone) {
                if (triggerId.HasValue) {
                    // The trigger's click starts the sequence and its first click group; each later one waits for
                    // another click on the trigger.
                    bool first = clickGroups.Child(TimingNamespace, "par").IsNone;
                    afterGroups = AppendTimingGroup(clickGroups, first ? 0U : null, ref nextId);
                } else {
                    // A main sequence click group waits for the click; one that starts the sequence without a click
                    // also begins with the sequence itself.
                    afterGroups = AppendTimingGroup(clickGroups, null, ref nextId);
                    if (resolved.Start != PowerPointTimelineStart.OnClick) {
                        OfficeXmlNode begin = AppendTimingChild(afterGroups.Parent.Child(TimingNamespace, "stCondLst"), "cond");
                        begin.SetAttribute("evt", "onBegin");
                        begin.SetInt32Attribute("delay", 0);
                        AppendTimingChild(begin, "tn").SetUInt32Attribute("val", ReadTimingId(sequence) ?? 0U);
                    }
                }
            }
            OfficeXmlNode afterGroup = afterGroups.LastChild;
            while (afterGroup.Exists && !afterGroup.Is(TimingNamespace, "par")) afterGroup = afterGroup.PreviousSibling;
            if (resolved.Start == PowerPointTimelineStart.WithPrevious && afterGroup.Exists) {
                return afterGroup.Child(TimingNamespace, "cTn").Child(TimingNamespace, "childTnLst");
            }
            uint delay = resolved.Start == PowerPointTimelineStart.AfterPrevious && afterGroup.Exists
                ? checked(GroupStart(afterGroup) + GroupLength(afterGroup))
                : 0U;
            return AppendTimingGroup(afterGroups, delay, ref nextId);
        }

        // A group with no delay waits indefinitely, for the click that starts it.
        private static OfficeXmlNode AppendTimingGroup(OfficeXmlNode parent, uint? delay, ref uint nextId) {
            OfficeXmlNode time = AppendTimingChild(AppendTimingChild(parent, "par"), "cTn");
            time.SetUInt32Attribute("id", NextTimingId(ref nextId));
            time.SetAttribute("fill", "hold");
            OfficeXmlNode condition = AppendTimingChild(AppendTimingChild(time, "stCondLst"), "cond");
            if (delay is uint value) condition.SetUInt32Attribute("delay", value);
            else condition.SetAttribute("delay", "indefinite");
            return AppendTimingChild(time, "childTnLst");
        }

        private static void AppendSlideCondition(OfficeXmlNode conditions, string trigger) {
            OfficeXmlNode condition = AppendTimingChild(conditions, "cond");
            condition.SetAttribute("evt", trigger);
            condition.SetInt32Attribute("delay", 0);
            AppendTimingChild(AppendTimingChild(condition, "tgtEl"), "sldTgt");
        }

        private static uint GroupStart(OfficeXmlNode group) =>
            group.Child(TimingNamespace, "cTn").Child(TimingNamespace, "stCondLst").Child(TimingNamespace, "cond").UInt32Attribute("delay") ?? 0U;

        // How long a group of effects that play together runs: its longest effect, counting each effect's own delay.
        private static uint GroupLength(OfficeXmlNode group) {
            ulong length = 0;
            foreach (OfficeXmlNode effect in group.Child(TimingNamespace, "cTn").Child(TimingNamespace, "childTnLst").Children(TimingNamespace, "par")) {
                OfficeXmlNode owner = effect.Child(TimingNamespace, "cTn");
                uint start = owner.Child(TimingNamespace, "stCondLst").Child(TimingNamespace, "cond").UInt32Attribute("delay") ?? 0U;
                foreach (OfficeXmlNode node in TimingNodesNamed(owner.Child(TimingNamespace, "childTnLst"), "cTn")) {
                    if (node.UInt32Attribute("dur") is not uint duration) continue;
                    uint offset = node.Child(TimingNamespace, "stCondLst").Child(TimingNamespace, "cond").UInt32Attribute("delay") ?? 0U;
                    ulong played = node.BooleanAttribute("autoRev") == true ? 2UL * duration : duration;
                    length = Math.Max(length, (ulong)start + offset + played);
                }
            }
            return checked((uint)length);
        }

        private static void AppendTriggerCondition(OfficeXmlNode conditions, uint triggerId) {
            OfficeXmlNode condition = AppendTimingChild(conditions, "cond");
            condition.SetAttribute("evt", "onClick");
            condition.SetInt32Attribute("delay", 0);
            AppendTimingChild(AppendTimingChild(condition, "tgtEl"), "spTgt").SetUInt32Attribute("spid", triggerId);
        }

        private static uint? TriggerShapeId(OfficeXmlNode sequenceTime) =>
            sequenceTime.Child(TimingNamespace, "stCondLst").Child(TimingNamespace, "cond")
                .Child(TimingNamespace, "tgtEl").Child(TimingNamespace, "spTgt").UInt32Attribute("spid");

        private uint? ValidateTimelineTrigger(PowerPointTimelineOptions options) {
            if (options.Trigger is not { } trigger) return null;
            if (!ReferenceEquals(trigger.OwnerSlide, this) || !IsOnSlide(trigger)) throw new ArgumentException("The trigger shape must belong to this slide.", nameof(options));
            return trigger.Id ?? throw new InvalidOperationException("The trigger shape has no shape identifier.");
        }

        // Whether the shape is still in the slide's shape tree, at any depth: a removed shape keeps its slide and id.
        private bool IsOnSlide(PowerPointShape shape) =>
            shape.XmlElement.IsInside(PartRef.Root.Child(TimingNamespace, "cSld").Child(TimingNamespace, "spTree"));

        private static OfficeXmlNode AppendTimingChild(OfficeXmlNode parent, string name) {
            OfficeXmlNode before = name == "tnLst" ? parent.Child(TimingNamespace, "bldLst") : default;
            if (before.IsNone) before = FindTerminalPresentationExtension(parent);
            return parent.InsertBefore(parent.CreateElement(TimingNamespace, name), before);
        }

        internal static OfficeXmlNode InsertSlideTiming(OfficeXmlNode slide) {
            OfficeXmlNode before = slide.Child(TimingNamespace, "extLst");
            if (before.IsNone) before = FindTerminalPresentationExtension(slide);
            return slide.InsertBefore(slide.CreateElement(TimingNamespace, "timing"), before);
        }

        private uint GetNextTimingId() => GetNextTimingId(PartRef.Root);

        private static uint GetNextTimingId(OfficeXmlNode slide) {
            uint maxId = MaximumTimingId(slide);
            if (maxId == uint.MaxValue) throw TimingIdsExhausted();
            return maxId + 1;
        }

        internal static uint MaximumTimingId(OfficeXmlNode slide) {
            uint maxId = 0;
            foreach (OfficeXmlNode node in TimingNodesNamed(slide, "cTn", allBranches: true)) {
                if (ReadTimingId(node) is uint id && id > maxId) maxId = id;
            }
            return maxId;
        }

        private static InvalidOperationException TimingIdsExhausted() =>
            new("The imported timing identifier space is exhausted.");

        private static OfficeXmlNode FindUniqueCommonTimeNode(OfficeXmlNode slide, uint timingId) {
            OfficeXmlNode match = default;
            OfficeXmlNode timing = slide.Child(TimingNamespace, "timing");
            foreach (OfficeXmlNode node in TimingNodesNamed(timing, "cTn")) {
                if (ReadTimingId(node) != timingId) continue;
                if (match.Exists) return default;
                match = node;
            }
            return match;
        }

        private static uint? ReadTimingId(OfficeXmlNode node) =>
            node.Attribute("id") is { } value ? XmlConvert.ToUInt32(value) : null;

        internal static OfficeXmlNode FindMediaTimingNode(OfficeXmlNode slide, string shapeId) {
            OfficeXmlNode timing = slide.Child(TimingNamespace, "timing");
            foreach (OfficeXmlNode node in TimingNodesNamed(timing, "cMediaNode")) {
                if (node.Child(TimingNamespace, "tgtEl").Child(TimingNamespace, "spTgt").Attribute("spid") == shapeId) return node;
            }
            return default;
        }

        private static IEnumerable<OfficeXmlNode> TimingNodesNamed(OfficeXmlNode root, string? name, bool allBranches = false) {
            if (root.IsNone) yield break;
            bool includeTargets = name is "sldTgt" or "spTgt";
            var pending = new Stack<(OfficeXmlNode Node, string Context)>();
            PushTimingChildren(root, root.LocalName, pending);
            while (pending.Count > 0) {
                (OfficeXmlNode node, string context) = pending.Pop();
                if (node.Is(TimingCompatibilityNamespace, "AlternateContent")) {
                    if (allBranches) {
                        for (OfficeXmlNode branch = node.LastChild; branch.Exists; branch = branch.PreviousSibling) {
                            if (branch.Is(TimingCompatibilityNamespace, "Choice") || branch.Is(TimingCompatibilityNamespace, "Fallback")) {
                                PushTimingChildren(branch, context, pending);
                            }
                        }
                    } else {
                        PushTimingChildren(PowerPointMarkupCompatibility.SelectBranch(node, P14Namespace), context, pending);
                    }
                } else if (node.NamespaceId == TimingNamespace &&
                           (IsTimingChild(context, node.LocalName) || includeTargets && IsTimingTargetChild(context, node.LocalName))) {
                    if (name == null || node.LocalName == name) yield return node;
                    PushTimingChildren(node, node.LocalName, pending);
                }
            }
        }

        private static void PushTimingChildren(OfficeXmlNode parent, string context, Stack<(OfficeXmlNode Node, string Context)> pending) {
            for (OfficeXmlNode child = parent.LastChild; child.Exists; child = child.PreviousSibling) {
                pending.Push((child, context));
            }
        }

        private static bool IsTimingChild(string parent, string child) => parent switch {
            "sld" => child == "timing",
            "timing" => child is "tnLst" or "bldLst",
            "bldLst" => child == "bldP",
            "bldP" => child == "tmplLst",
            "tmplLst" => child == "tmpl",
            "tmpl" => child == "tnLst",
            "tnLst" => child == "par",
            "childTnLst" or "subTnLst" => child is "par" or "seq" or "excl" or "anim" or "animClr" or "animEffect"
                or "animMotion" or "animRot" or "animScale" or "cmd" or "set" or "audio" or "video",
            "par" or "seq" or "excl" or "cBhvr" or "cMediaNode" => child == "cTn",
            "anim" or "animClr" or "animEffect" or "animMotion" or "animRot" or "animScale" or "cmd" or "set" => child == "cBhvr",
            "audio" or "video" => child == "cMediaNode",
            "cTn" => child is "childTnLst" or "subTnLst",
            _ => false
        };

        private static bool IsTimingTargetChild(string parent, string child) => parent switch {
            "cBhvr" or "cMediaNode" or "cond" or "endSync" => child == "tgtEl",
            "tgtEl" => child is "spTgt" or "sldTgt",
            "cTn" => child is "stCondLst" or "endCondLst" or "endSync",
            "seq" => child is "prevCondLst" or "nextCondLst",
            "stCondLst" or "endCondLst" or "prevCondLst" or "nextCondLst" => child == "cond",
            _ => false
        };

        private static void ValidateTimelineOptions(PowerPointTimelineOptions options) {
            if (options.DurationMilliseconds == 0) throw new ArgumentOutOfRangeException(nameof(options), "Duration must be positive.");
            if (!Enum.IsDefined(typeof(PowerPointTimelineStart), options.Start)) throw new ArgumentOutOfRangeException(nameof(options));
        }
    }
}
