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
        if (value == PowerPointSlideTransition.None) {
            transition.RemoveKeepingLeadingMarkup();
            return;
        }

        OfficeXmlNode scope = transition;
        var prior = new List<OfficeXmlNode>();
        foreach (OfficeXmlNode branch in SelectedTransitionScopes(transition)) {
            foreach (OfficeXmlNode child in branch.Children()) {
                if (IsKnownTransitionEffect(child)) prior.Add(child);
            }
            if (prior.Count == 0) continue;
            scope = branch;
            break;
        }
        OfficeXmlNode effect = CreateClassicTransition(scope, value);
        if (effect.IsNone) effect = value == PowerPointSlideTransition.Morph
            ? CreateCompatibleMorphEffect(slide, scope) : CreatePowerPoint2010Transition(scope, value);
        if (effect.Exists) {
            OfficeXmlNode before = prior.Count == 0 ? scope.Child(TransitionPresentationNamespace, "sndAc") : prior[0];
            if (before.IsNone) before = FindTerminalPresentationExtension(scope);
            if (scope.Tree is { } tree) tree.InsertAfterAdjacentMarkup(scope.Node, effect.Node, before.Exists ? before.Node : OfficeXmlTree.NoNode);
            else scope.InsertBefore(effect, before);
        }
        foreach (OfficeXmlNode previous in prior) previous.RemoveKeepingLeadingMarkup();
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

    private static IEnumerable<OfficeXmlNode> SelectedTransitionScopes(OfficeXmlNode context) {
        if (context.IsNone) yield break;
        yield return context;
        const int mc = TransitionCompatibilityNamespace;
        if (context.Child(mc, "AlternateContent").IsNone) yield break;
        var pending = new Stack<OfficeXmlNode>();
        PushAlternates(context);
        while (pending.Count > 0) {
            OfficeXmlNode branch = PowerPointMarkupCompatibility.SelectBranch(pending.Pop(), SupportedTransitionNamespaces);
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
                (node.LocalName is "flash" or "warp" or "prism" or "ferris" && node.NamespaceUri == P14Namespace);
}
