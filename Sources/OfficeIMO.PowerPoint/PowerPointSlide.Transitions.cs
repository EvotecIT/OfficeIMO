using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private const int TransitionPresentationNamespace = OfficeXmlNamespaces.PresentationML;
        private const int TransitionCompatibilityNamespace = OfficeXmlNamespaces.MarkupCompatibility;
        private const string PowerPoint2012Namespace = "http://schemas.microsoft.com/office/powerpoint/2012/main";
        private const OfficeOpenXmlFileFormatVersion LatestTransitionTarget = OfficeOpenXmlFileFormatVersion.Microsoft365;

        /// <summary>Transition applied when moving to this slide.</summary>
        public PowerPointSlideTransition Transition {
            get => GetOwnedTransitionValue(GetTransitionNode(), OwnerDocument.SlideTransitionCompatibilityTarget);
            set {
                PowerPointPartRef part = PartRef;
                OfficeXmlNode root = part.Root;
                OfficeXmlNode previous = GetTransitionNode(root);
                string[] soundIds = GetTransitionSoundRelationshipIds();
                OfficeXmlNode alternate = previous.Parent.Parent;
                bool wrapped = alternate.Is(TransitionCompatibilityNamespace, "AlternateContent");
                bool hasWrappedEffect = value != PowerPointSlideTransition.None &&
                    previous.Child(TransitionCompatibilityNamespace, "AlternateContent").Exists;
                if (hasWrappedEffect || wrapped && (alternate.Parent != root || !IsPlainMorphAlternate(alternate, previous))) {
                    if (value == PowerPointSlideTransition.None) {
                        foreach (OfficeXmlNode transition in GetTransitionNodes(root).ToList()) {
                            transition.RemoveKeepingLeadingMarkup();
                        }
                    } else {
                        EditSelectedTransition(root, previous, value);
                    }
                    part.MarkEdited();
                    RemoveUnusedSlideSounds(soundIds);
                    return;
                }
                PowerPointSlideTransitionSpeed? speed = ReadTransitionSpeed(previous);
                double? duration = ReadTransitionSeconds(previous.Attribute(P14Namespace, "dur"));
                bool? advanceOnClick = previous.BooleanAttribute("advClick");
                double? advanceAfter = ReadTransitionSeconds(previous.Attribute("advTm"));
                OfficeXmlNode sound = previous.Child(TransitionPresentationNamespace, "sndAc");

                if (wrapped) alternate.RemoveKeepingLeadingMarkup();
                else if (previous.Exists) previous.RemoveKeepingLeadingMarkup();

                if (value == PowerPointSlideTransition.Morph) {
                    WriteMorphTransition(root);
                } else if (value != PowerPointSlideTransition.None) {
                    OfficeXmlNode transition = CreateDirectTransition(root);
                    OfficeXmlNode effect = CreateClassicTransition(transition, value);
                    if (effect.IsNone) effect = CreatePowerPoint2010Transition(transition, value);
                    if (effect.Exists) transition.Append(effect);
                }

                foreach (OfficeXmlNode transition in GetTransitionNodes(root)) {
                    if (sound.Exists) transition.Append(sound.Clone(preserveMarkup: true));
                    WriteTransitionSpeed(transition, speed);
                    WriteTransitionDuration(transition, duration);
                    transition.SetBooleanAttribute("advClick", advanceOnClick);
                    transition.SetAttribute("advTm", ToMillisecondsString(advanceAfter));
                }

                part.MarkEdited();
                RemoveUnusedSlideSounds(soundIds);
            }
        }

        private static PowerPointSlideTransition GetOwnedTransitionValue(OfficeXmlNode transition, OfficeOpenXmlFileFormatVersion? target) {
            PowerPointSlideTransition direct = ReadTransitionEffect(transition);
            if (direct != PowerPointSlideTransition.None || transition.Child(TransitionCompatibilityNamespace, "AlternateContent").IsNone)
                return direct;
            foreach (OfficeXmlNode scope in SelectedTransitionScopes(transition, target)) {
                if (scope == transition) continue;
                PowerPointSlideTransition value = ReadTransitionEffect(scope);
                if (value != PowerPointSlideTransition.None) return value;
            }
            return PowerPointSlideTransition.None;
        }

        private static PowerPointSlideTransition ReadTransitionEffect(OfficeXmlNode transition) {
            if (transition.IsNone) return PowerPointSlideTransition.None;
            if (ReadClassicTransition(transition) is { } classic) return classic;
            if (transition.Child(P14Namespace, "flash").Exists) return PowerPointSlideTransition.Flash;

            OfficeXmlNode warp = transition.Child(P14Namespace, "warp");
            if (warp.Exists) return warp.Attribute("dir") == "out" ? PowerPointSlideTransition.WarpOut : PowerPointSlideTransition.WarpIn;
            if (transition.Child(P14Namespace, "prism").Exists) return PowerPointSlideTransition.Prism;

            OfficeXmlNode ferris = transition.Child(P14Namespace, "ferris");
            if (ferris.Exists) return ferris.Attribute("dir") == "r" ? PowerPointSlideTransition.FerrisRight : PowerPointSlideTransition.FerrisLeft;
            if (transition.Child(P159Namespace, "morph").Exists) return PowerPointSlideTransition.Morph;

            return string.Equals(transition.Child(PowerPoint2012Namespace, "prstTrans").Attribute("prst"), "morph", StringComparison.OrdinalIgnoreCase)
                ? PowerPointSlideTransition.Morph : PowerPointSlideTransition.None;
        }

        private static OfficeXmlNode CreatePowerPoint2010Transition(OfficeXmlNode transition, PowerPointSlideTransition value) {
            (string? name, string? attribute, string? attributeValue) = value switch {
                PowerPointSlideTransition.Flash => ("flash", null, null),
                PowerPointSlideTransition.WarpIn => ("warp", "dir", "in"),
                PowerPointSlideTransition.WarpOut => ("warp", "dir", "out"),
                PowerPointSlideTransition.Prism => ("prism", "isContent", "1"),
                PowerPointSlideTransition.FerrisLeft => ("ferris", "dir", "l"),
                PowerPointSlideTransition.FerrisRight => ("ferris", "dir", "r"),
                _ => default
            };
            if (name == null) return default;
            transition.DeclareNamespace("p14", P14Namespace);
            OfficeXmlNode effect = transition.CreateElement(P14Namespace, name, "p14");
            if (attribute != null) effect.SetAttribute(attribute, attributeValue);
            return effect;
        }

        /// <summary>Gets or sets the optional transition playback speed.</summary>
        public PowerPointSlideTransitionSpeed? TransitionSpeed {
            get => ReadTransitionSpeed(GetTransitionNode());
            set {
                PowerPointPartRef part = PartRef;
                foreach (OfficeXmlNode transition in GetTransitionNodes(part.Root)) {
                    WriteTransitionSpeed(transition, value);
                    part.MarkEdited();
                }
            }
        }

        /// <summary>Gets or sets the optional transition duration in seconds.</summary>
        public double? TransitionDurationSeconds {
            get => ReadTransitionSeconds(GetTransitionNode().Attribute(P14Namespace, "dur"));
            set {
                PowerPointPartRef part = PartRef;
                foreach (OfficeXmlNode transition in GetTransitionNodes(part.Root)) {
                    WriteTransitionDuration(transition, value);
                    part.MarkEdited();
                }
            }
        }

        /// <summary>Gets or sets whether clicking advances the slide.</summary>
        public bool? TransitionAdvanceOnClick {
            get => GetTransitionNode().BooleanAttribute("advClick");
            set {
                PowerPointPartRef part = PartRef;
                foreach (OfficeXmlNode transition in GetTransitionNodes(part.Root)) {
                    transition.SetBooleanAttribute("advClick", value);
                    part.MarkEdited();
                }
            }
        }

        /// <summary>Gets or sets the optional automatic-advance time in seconds.</summary>
        public double? TransitionAdvanceAfterSeconds {
            get => ReadTransitionSeconds(GetTransitionNode().Attribute("advTm"));
            set {
                PowerPointPartRef part = PartRef;
                foreach (OfficeXmlNode transition in GetTransitionNodes(part.Root)) {
                    transition.SetAttribute("advTm", ToMillisecondsString(value));
                    part.MarkEdited();
                }
            }
        }

        private static PowerPointSlideTransitionSpeed? ReadTransitionSpeed(OfficeXmlNode node) => node.Attribute("spd") switch {
            "slow" => PowerPointSlideTransitionSpeed.Slow,
            "fast" => PowerPointSlideTransitionSpeed.Fast,
            "med" => PowerPointSlideTransitionSpeed.Medium,
            _ => null
        };

        private static void WriteTransitionSpeed(OfficeXmlNode node, PowerPointSlideTransitionSpeed? speed) =>
            node.SetAttribute("spd", speed switch {
                PowerPointSlideTransitionSpeed.Slow => "slow",
                PowerPointSlideTransitionSpeed.Fast => "fast",
                PowerPointSlideTransitionSpeed.Medium => "med",
                _ => null
            });

        private static double? ReadTransitionSeconds(string? value) => uint.TryParse(value, out uint milliseconds)
            ? milliseconds / 1000.0 : null;

        private static string? ToMillisecondsString(double? seconds) {
            if (!seconds.HasValue) return null;
            uint milliseconds = seconds.Value < 0 ? 0 : (uint)Math.Round(seconds.Value * 1000.0, MidpointRounding.AwayFromZero);
            return milliseconds.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        private static void WriteTransitionDuration(OfficeXmlNode transition, double? seconds) {
            if (seconds.HasValue) {
                EnsureTransitionNamespace(transition, "p14", P14Namespace);
                OfficeXmlNode slide = transition.AncestorOrSelf(TransitionPresentationNamespace, "sld");
                if (slide.Exists) MarkNamespaceIgnorable(slide, "p14", P14Namespace);
            }
            transition.SetAttribute(P14Namespace, "dur", ToMillisecondsString(seconds));
        }

        /// <summary>Adds the element that holds the timing of a slide change, for a slide that changes without an effect.</summary>
        internal void EnsureTransitionNode() {
            if (GetTransitionNode().Exists) return;
            CreateDirectTransition(PartRef.Root);
            PartRef.MarkEdited();
        }

        internal OfficeXmlNode GetTransitionNode() => GetTransitionNode(PartRef.Root, OwnerDocument.SlideTransitionCompatibilityTarget);

        private static OfficeXmlNode GetTransitionNode(OfficeXmlNode root, OfficeOpenXmlFileFormatVersion? target = null) {
            OfficeXmlNode direct = root.Child(TransitionPresentationNamespace, "transition");
            if (direct.Exists) return direct;
            if (target is { } version) {
                foreach (OfficeXmlNode alternate in root.Children(TransitionCompatibilityNamespace, "AlternateContent")) {
                    OfficeXmlNode transition = FindBranchTransition(PowerPointMarkupCompatibility.SelectBranch(alternate, version), target);
                    if (transition.Exists) return transition;
                }
                return default;
            }
            foreach (OfficeXmlNode branch in GetAlternateTransitionNodes(GetTransitionAlternate(root))) {
                if (branch.Exists) return branch;
            }
            return default;
        }

        private static IEnumerable<OfficeXmlNode> GetTransitionNodes(OfficeXmlNode root) {
            OfficeXmlNode direct = root.Child(TransitionPresentationNamespace, "transition");
            if (direct.Exists) {
                yield return direct;
                yield break;
            }
            foreach (OfficeXmlNode branch in GetAlternateTransitionNodes(GetTransitionAlternate(root))) {
                if (branch.Exists) yield return branch;
            }
        }

        private static OfficeXmlNode GetTransitionAlternate(OfficeXmlNode root) {
            foreach (OfficeXmlNode alternate in root.Children(TransitionCompatibilityNamespace, "AlternateContent")) {
                if (GetAlternateTransitionNodes(alternate).Any(branch => branch.Exists)) return alternate;
            }
            return default;
        }

        private static IEnumerable<OfficeXmlNode> GetAlternateTransitionNodes(OfficeXmlNode alternate) {
            OfficeXmlNode selected = PowerPointMarkupCompatibility.SelectBranch(alternate, LatestTransitionTarget);
            OfficeXmlNode transition = FindBranchTransition(selected);
            if (transition.IsNone) yield break;
            yield return transition;

            // Apply shared playback settings to the supported alternatives and the fallback for older readers.
            foreach (OfficeXmlNode branch in alternate.Children()) {
                if (branch == selected || !(branch.Is(TransitionCompatibilityNamespace, "Fallback") ||
                    branch.Is(TransitionCompatibilityNamespace, "Choice") &&
                    PowerPointMarkupCompatibility.SupportsChoice(branch, LatestTransitionTarget))) continue;
                if (FindBranchTransition(branch) is { Exists: true } other) yield return other;
            }
        }

        private static OfficeXmlNode FindBranchTransition(OfficeXmlNode branch, OfficeOpenXmlFileFormatVersion? target = null) => SelectedTransitionScopes(branch, target)
            .Select(scope => scope.Child(TransitionPresentationNamespace, "transition"))
            .FirstOrDefault(node => node.Exists);

        private static void WriteMorphTransition(OfficeXmlNode slide) {
            MarkNamespaceIgnorable(slide, "p159", P159Namespace);
            OfficeXmlNode alternate = slide.CreateElement(TransitionCompatibilityNamespace, "AlternateContent");
            OfficeXmlNode choice = alternate.Append(alternate.CreateElement(TransitionCompatibilityNamespace, "Choice"));
            choice.SetAttribute("Requires", "p159");
            // Created from the slide: the detached compatibility branch has no slide context of its own.
            OfficeXmlNode transition = choice.Append(slide.CreateElement(TransitionPresentationNamespace, "transition"));
            transition.DeclareNamespace("p159", P159Namespace);
            transition.Append(CreateMorphEffect(transition));

            OfficeXmlNode fallback = alternate.Append(alternate.CreateElement(TransitionCompatibilityNamespace, "Fallback"));
            OfficeXmlNode alternative = fallback.Append(slide.CreateElement(TransitionPresentationNamespace, "transition"));
            alternative.Append(alternative.CreateElement(TransitionPresentationNamespace, "fade"));

            slide.InsertBefore(alternate, TransitionInsertionPoint(slide));
        }

        private static OfficeXmlNode CreateDirectTransition(OfficeXmlNode slide) =>
            slide.InsertBefore(slide.CreateElement(TransitionPresentationNamespace, "transition"), TransitionInsertionPoint(slide));

        private static OfficeXmlNode TransitionInsertionPoint(OfficeXmlNode slide) {
            OfficeXmlNode before = slide.Child(TransitionPresentationNamespace, "timing");
            if (before.IsNone) before = FindTerminalPresentationExtension(slide);
            if (before.IsNone) {
                OfficeXmlNode after = slide.Child(TransitionPresentationNamespace, "clrMapOvr");
                if (after.IsNone) after = slide.Child(TransitionPresentationNamespace, "cSld");
                before = after.NextNode();
            }
            return before;
        }

        private static void EnsureTransitionNamespace(OfficeXmlNode node, string prefix, string uri) {
            if (!string.Equals(node.LookupNamespace(prefix), uri, StringComparison.Ordinal)) node.DeclareNamespace(prefix, uri);
        }

        private static void MarkNamespaceIgnorable(OfficeXmlNode slide, string prefix, string uri) {
            EnsureTransitionNamespace(slide, "mc", MarkupCompatibilityNamespace);
            EnsureTransitionNamespace(slide, prefix, uri);
            List<string> ignorable = (slide.Attribute(TransitionCompatibilityNamespace, "Ignorable") ?? string.Empty)
                .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).ToList();
            if (!ignorable.Contains(prefix, StringComparer.Ordinal)) ignorable.Add(prefix);
            slide.SetAttribute(TransitionCompatibilityNamespace, "Ignorable", string.Join(" ", ignorable));
        }
    }
}
