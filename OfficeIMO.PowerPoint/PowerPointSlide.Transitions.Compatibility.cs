using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public partial class PowerPointSlide {
    private static bool IsPlainMorphAlternate(OfficeXmlNode alternate, OfficeXmlNode choiceTransition) {
        const int mc = TransitionCompatibilityNamespace;
        const int p = TransitionPresentationNamespace;
        OfficeXmlNode choice = alternate.FirstChild;
        OfficeXmlNode fallback = choice.NextSibling;
        if (!RequiresMorphNamespace(choice) || choice.Attributes().Any(attribute => attribute.NamespaceUri.Length != 0 || attribute.LocalName != "Requires") ||
            choice.FirstChild != choiceTransition ||
            !fallback.Is(mc, "Fallback") || fallback.NextSibling.Exists || alternate.HasAttributes || fallback.HasAttributes) return false;

        OfficeXmlNode fallbackTransition = fallback.FirstChild;
        return IsPlainBranch(choice, choiceTransition, choiceTransition.Child(P159Namespace, "morph")) &&
            IsPlainBranch(fallback, fallbackTransition, fallbackTransition.Child(p, "fade")) &&
            !HasProducerMarkup(alternate, choice, fallback);

        static bool IsPlainBranch(OfficeXmlNode branch, OfficeXmlNode transition, OfficeXmlNode effect) {
            if (!transition.Is(p, "transition") || transition.NextSibling.Exists || effect.IsNone ||
                HasProducerMarkup(branch, transition) || HasProducerMarkup(transition, effect)) return false;
            foreach (OfficeXmlNode child in transition.Children()) {
                if (child != effect && (!child.Is(p, "sndAc") || HasProducerMarkup(transition, child))) return false;
            }
            return true;
        }

        static bool HasProducerMarkup(OfficeXmlNode owner, params OfficeXmlNode[] children) =>
            owner.Tree is { } tree && (tree.HasTrailingMarkup(owner.Node) || children.Any(child => tree.HasLeadingMarkup(child.Node)));
    }

    private static bool RequiresMorphNamespace(OfficeXmlNode choice) =>
        choice.Is(TransitionCompatibilityNamespace, "Choice") && choice.Attribute("Requires") == "p159" &&
        choice.LookupNamespace("p159") == P159Namespace;

    private static void EditSelectedTransition(OfficeXmlNode slide, OfficeXmlNode transition, PowerPointSlideTransition value) {
        OfficeXmlNode scope = transition;
        foreach (OfficeXmlNode branch in SelectedTransitionScopes(transition)) {
            if (!HasKnownTransitionEffect(branch)) continue;
            scope = branch;
            break;
        }
        if (!ReplaceTransitionEffect(slide, scope, value, requireExistingEffect: false)) return;

        OfficeXmlNode container = transition;
        for (OfficeXmlNode parent = transition.Parent; parent.Exists && parent != slide; parent = parent.Parent) {
            if (parent.Is(TransitionCompatibilityNamespace, "AlternateContent")) container = parent;
        }
        foreach (OfficeXmlNode alternative in CompatibleTransitionScopes(container)) {
            if (alternative != scope) ReplaceTransitionEffect(slide, alternative, value, requireExistingEffect: true);
        }
    }

    // Returns whether the replacement can also be represented in older readers.
    private static bool ReplaceTransitionEffect(OfficeXmlNode slide, OfficeXmlNode scope, PowerPointSlideTransition value,
        bool requireExistingEffect) {
        var prior = new List<OfficeXmlNode>();
        foreach (OfficeXmlNode child in scope.Children()) {
            if (IsKnownTransitionEffect(child)) prior.Add(child);
        }
        if (requireExistingEffect && prior.Count == 0) return false;
        OfficeXmlNode effect = CreateClassicTransition(scope, value);
        bool classic = effect.Exists;
        if (effect.IsNone) effect = value == PowerPointSlideTransition.Morph
            ? CreateCompatibleMorphEffect(slide, scope) : CreatePowerPoint2010Transition(scope, value);
        if (effect.Exists) {
            OfficeXmlNode before = prior.Count == 0 ? scope.Child(TransitionPresentationNamespace, "sndAc") : prior[0];
            if (before.IsNone) before = FindTerminalPresentationExtension(scope);
            if (scope.Tree is { } tree) tree.InsertAfterAdjacentMarkup(scope.Node, effect.Node, before.Exists ? before.Node : OfficeXmlTree.NoNode);
            else scope.InsertBefore(effect, before);
        }
        foreach (OfficeXmlNode previous in prior) previous.RemoveKeepingLeadingMarkup();
        return classic;
    }

    private static bool HasKnownTransitionEffect(OfficeXmlNode scope) {
        foreach (OfficeXmlNode child in scope.Children()) {
            if (IsKnownTransitionEffect(child)) return true;
        }
        return false;
    }

    private static IEnumerable<OfficeXmlNode> CompatibleTransitionScopes(OfficeXmlNode root) {
        const int mc = TransitionCompatibilityNamespace;
        const int p = TransitionPresentationNamespace;
        var pending = new Stack<OfficeXmlNode>();
        pending.Push(root);
        while (pending.Count != 0) {
            OfficeXmlNode scope = pending.Pop();
            if (scope.Is(mc, "AlternateContent")) {
                foreach (OfficeXmlNode branch in scope.Children()) {
                    if (branch.Is(mc, "Fallback") || branch.Is(mc, "Choice") &&
                        PowerPointMarkupCompatibility.SupportsChoice(branch, LatestTransitionTarget)) pending.Push(branch);
                }
            } else {
                yield return scope;
                foreach (OfficeXmlNode node in scope.Children()) {
                    if (node.Is(p, "transition") || node.Is(mc, "AlternateContent")) pending.Push(node);
                }
            }
        }
    }

    private static OfficeXmlNode CreateCompatibleMorphEffect(OfficeXmlNode slide, OfficeXmlNode scope) {
        MarkNamespaceIgnorable(slide, "p159", P159Namespace);
        if (RequiresMorphNamespace(scope) || RequiresMorphNamespace(scope.Parent)) return CreateMorphEffect(scope);
        const int mc = TransitionCompatibilityNamespace;
        OfficeXmlNode alternate = scope.CreateElement(mc, "AlternateContent");
        OfficeXmlNode choice = alternate.Append(alternate.CreateElement(mc, "Choice"));
        choice.SetAttribute("Requires", "p159");
        if (scope.LookupNamespace("p159") != P159Namespace) choice.DeclareNamespace("p159", P159Namespace);
        choice.Append(CreateMorphEffect(choice));
        OfficeXmlNode fallback = alternate.Append(alternate.CreateElement(mc, "Fallback"));
        fallback.Append(scope.CreateElement(TransitionPresentationNamespace, "fade"));
        return alternate;
    }

    private static OfficeXmlNode CreateMorphEffect(OfficeXmlNode context) {
        OfficeXmlNode effect = context.CreateElement(P159Namespace, "morph", "p159");
        effect.DeclareNamespace("p159", P159Namespace);
        effect.SetAttribute("option", "byObject");
        return effect;
    }

    private static IEnumerable<OfficeXmlNode> SelectedTransitionScopes(OfficeXmlNode context, OfficeOpenXmlFileFormatVersion? target = null) {
        if (context.IsNone) yield break;
        yield return context;
        const int mc = TransitionCompatibilityNamespace;
        if (context.Child(mc, "AlternateContent").IsNone) yield break;
        var pending = new Stack<OfficeXmlNode>();
        PushAlternates(context);
        while (pending.Count > 0) {
            OfficeXmlNode alternate = pending.Pop();
            OfficeXmlNode branch = PowerPointMarkupCompatibility.SelectBranch(alternate, target ?? LatestTransitionTarget);
            if (branch.IsNone) continue;
            yield return branch;
            PushAlternates(branch);
        }

        void PushAlternates(OfficeXmlNode scope) {
            for (OfficeXmlNode child = scope.LastChild; child.Exists; child = child.PreviousSibling) {
                if (child.Is(mc, "AlternateContent")) pending.Push(child);
            }
        }
    }

    private static bool IsKnownTransitionEffect(OfficeXmlNode node) =>
        node.NamespaceId == TransitionPresentationNamespace
            ? node.LocalName is "blinds" or "checker" or "circle" or "comb" or "cover" or "cut" or "diamond" or "dissolve" or
                "fade" or "newsflash" or "plus" or "pull" or "push" or "random" or "randomBar" or "split" or "strips" or
                "wedge" or "wheel" or "wipe" or "zoom"
            : node.Is(P159Namespace, "morph") || node.Is(PowerPoint2012Namespace, "prstTrans") ||
                (node.NamespaceUri == P14Namespace && node.LocalName is "vortex" or "switch" or "flip" or "ripple" or
                    "honeycomb" or "prism" or "doors" or "window" or "ferris" or "gallery" or "conveyor" or "pan" or
                    "glitter" or "warp" or "flythrough" or "flash" or "shred" or "reveal" or "wheelReverse");
}
