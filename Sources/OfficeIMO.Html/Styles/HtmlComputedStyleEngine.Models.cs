namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    private sealed class StyleDeclaration {
        internal StyleDeclaration(string propertyName, string value, bool isImportant) {
            Value = propertyName.StartsWith("--", StringComparison.Ordinal) ? value : HtmlCssValueFunctions.FoldNumericMath(value);
            IsImportant = isImportant;
            IsSupported = IsSupportedDeclarationValue(propertyName, Value);
        }

        internal string Value { get; }
        internal bool IsImportant { get; }
        internal bool IsSupported { get; }
        internal int DeclarationOrder { get; set; }
    }

    private sealed class CascadedProperty {
        internal CascadedProperty(
            string value,
            bool isImportant,
            Specificity specificity,
            int order,
            CascadeLayerOrder? layerOrder = null,
            IEnumerable<CascadedProperty>? alternatives = null,
            bool inheritsComputedValue = false,
            int declarationOrder = 0,
            bool deferredFontShorthand = false,
            string? authoredValue = null,
            OfficeIMO.Html.Css.HtmlCssCascadeSourceKind source = OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.StyleRule,
            string? selector = null,
            string? layerName = null, string? deferredLayoutShorthand = null) {
            Value = value;
            AuthoredValue = authoredValue ?? value;
            HasValue = true;
            IsImportant = isImportant;
            Specificity = specificity;
            Order = order;
            DeclarationOrder = declarationOrder;
            LayerOrder = layerOrder;
            Alternatives = MaterializeAlternatives(alternatives);
            InheritsComputedValue = inheritsComputedValue;
            IsDeferredFontShorthand = deferredFontShorthand;
            Source = source;
            Selector = selector;
            LayerName = layerName;
            DeferredLayoutShorthand = deferredLayoutShorthand;
        }

        private CascadedProperty(bool isImportant, Specificity specificity, int order, CascadeLayerOrder? layerOrder,
            IEnumerable<CascadedProperty>? alternatives, bool revertsLayer, int declarationOrder, string authoredValue,
            OfficeIMO.Html.Css.HtmlCssCascadeSourceKind source, string? selector, string? layerName) {
            Value = string.Empty;
            AuthoredValue = authoredValue;
            HasValue = false;
            IsImportant = isImportant;
            Specificity = specificity;
            Order = order;
            DeclarationOrder = declarationOrder;
            LayerOrder = layerOrder;
            Alternatives = MaterializeAlternatives(alternatives);
            RevertsLayer = revertsLayer;
            InheritsComputedValue = false;
            Source = source;
            Selector = selector;
            LayerName = layerName;
        }

        internal static CascadedProperty Clear(bool isImportant, Specificity specificity, int order, CascadeLayerOrder? layerOrder,
            IEnumerable<CascadedProperty>? alternatives, int declarationOrder = 0, string authoredValue = "",
            OfficeIMO.Html.Css.HtmlCssCascadeSourceKind source = OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.StyleRule,
            string? selector = null, string? layerName = null) {
            return new CascadedProperty(isImportant, specificity, order, layerOrder, alternatives, revertsLayer: false,
                declarationOrder, authoredValue, source, selector, layerName);
        }

        internal static CascadedProperty RevertLayer(bool isImportant, Specificity specificity, int order, CascadeLayerOrder? layerOrder,
            IEnumerable<CascadedProperty>? alternatives, int declarationOrder = 0, string authoredValue = "revert-layer",
            OfficeIMO.Html.Css.HtmlCssCascadeSourceKind source = OfficeIMO.Html.Css.HtmlCssCascadeSourceKind.StyleRule,
            string? selector = null, string? layerName = null) =>
            new CascadedProperty(isImportant, specificity, order, layerOrder, alternatives, revertsLayer: true,
                declarationOrder, authoredValue, source, selector, layerName);

        internal string Value { get; }
        internal string AuthoredValue { get; }
        internal bool HasValue { get; }
        internal bool IsImportant { get; }
        internal Specificity Specificity { get; }
        internal int Order { get; }
        internal int DeclarationOrder { get; }
        internal CascadeLayerOrder? LayerOrder { get; }
        internal IReadOnlyList<CascadedProperty> Alternatives { get; }
        internal bool RevertsLayer { get; }
        internal bool InheritsComputedValue { get; }
        internal bool IsDeferredFontShorthand { get; }
        internal OfficeIMO.Html.Css.HtmlCssCascadeSourceKind Source { get; }
        internal string? Selector { get; }
        internal string? LayerName { get; }
        internal string? DeferredLayoutShorthand { get; }

        internal CascadedProperty WithAlternative(CascadedProperty alternative) {
            IReadOnlyList<CascadedProperty> alternatives = new AlternativeChain(alternative, Alternatives);
            return RevertsLayer
                ? RevertLayer(IsImportant, Specificity, Order, LayerOrder, alternatives, DeclarationOrder, AuthoredValue, Source, Selector, LayerName)
                : HasValue
                    ? new CascadedProperty(Value, IsImportant, Specificity, Order, LayerOrder, alternatives, InheritsComputedValue,
                        DeclarationOrder, IsDeferredFontShorthand, AuthoredValue, Source, Selector, LayerName, DeferredLayoutShorthand)
                    : Clear(IsImportant, Specificity, Order, LayerOrder, alternatives, DeclarationOrder, AuthoredValue, Source, Selector, LayerName);
        }

        private static IReadOnlyList<CascadedProperty> MaterializeAlternatives(IEnumerable<CascadedProperty>? alternatives) =>
            alternatives switch {
                null => Array.Empty<CascadedProperty>(),
                IReadOnlyList<CascadedProperty> list => list,
                _ => alternatives.ToArray()
            };

        // A cascade may contain many declarations for one property. Share the
        // previous candidate history instead of copying it at every insertion.
        internal sealed class AlternativeChain : IReadOnlyList<CascadedProperty> {
            private readonly CascadedProperty _head;
            private readonly IReadOnlyList<CascadedProperty> _tail;

            internal AlternativeChain(CascadedProperty head, IReadOnlyList<CascadedProperty> tail) {
                _head = head;
                _tail = tail;
                Count = checked(tail.Count + 1);
            }

            public int Count { get; }

            public CascadedProperty this[int index] {
                get {
                    if ((uint)index >= (uint)Count) throw new ArgumentOutOfRangeException(nameof(index));
                    IReadOnlyList<CascadedProperty> current = this;
                    while (current is AlternativeChain chain) {
                        if (index == 0) return chain._head;
                        index--;
                        current = chain._tail;
                    }
                    return current[index];
                }
            }

            public IEnumerator<CascadedProperty> GetEnumerator() {
                IReadOnlyList<CascadedProperty> current = this;
                while (current is AlternativeChain chain) {
                    yield return chain._head;
                    current = chain._tail;
                }
                foreach (CascadedProperty candidate in current) yield return candidate;
            }

            System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
        }
    }

    private readonly struct CssKeywordResolution {
        private CssKeywordResolution(bool hasValue, string value, bool inheritsComputedValue = false) {
            HasValue = hasValue;
            Value = value;
            InheritsComputedValue = inheritsComputedValue;
        }

        internal static CssKeywordResolution Clear => new CssKeywordResolution(false, string.Empty);
        internal static CssKeywordResolution ForValue(string value) => new CssKeywordResolution(true, value);
        internal static CssKeywordResolution ForInheritedValue(string value) => new CssKeywordResolution(true, value, inheritsComputedValue: true);

        internal bool HasValue { get; }
        internal string Value { get; }
        internal bool InheritsComputedValue { get; }
    }

    private sealed class Specificity {
        internal Specificity(int ids, int classesAttributesAndPseudoClasses, int elements) {
            Ids = ids;
            ClassesAttributesAndPseudoClasses = classesAttributesAndPseudoClasses;
            Elements = elements;
        }

        internal int Ids { get; }
        internal int ClassesAttributesAndPseudoClasses { get; }
        internal int Elements { get; }
        internal static Specificity Inherited { get; } = new Specificity(-1, -1, -1);
        internal static Specificity PresentationalHint { get; } = new Specificity(0, 0, 0);
        internal static Specificity Inline { get; } = new Specificity(int.MaxValue, int.MaxValue, int.MaxValue);

        internal int CompareTo(Specificity other) {
            if (Ids != other.Ids) {
                return Ids.CompareTo(other.Ids);
            }

            if (ClassesAttributesAndPseudoClasses != other.ClassesAttributesAndPseudoClasses) {
                return ClassesAttributesAndPseudoClasses.CompareTo(other.ClassesAttributesAndPseudoClasses);
            }

            return Elements.CompareTo(other.Elements);
        }
    }

    private sealed class StyleRule {
        internal StyleRule(
            string selector,
            Specificity specificity,
            int order,
            IDictionary<string, StyleDeclaration> declarations,
            CascadeLayerOrder? layerOrder = null,
            string? layerName = null,
            IEnumerable<ContainerRuleCondition>? containerConditions = null,
            OfficeIMO.Html.Css.HtmlCssNamespaceContext? namespaceContext = null,
            AngleSharp.Css.Dom.ISelector? providerSelector = null) {
            Selector = selector;
            bool isPseudoElement = TryParsePseudoElementSelector(selector, out string hostSelector, out HtmlPseudoElementKind pseudoKind);
            PseudoElementKind = isPseudoElement ? pseudoKind : null;
            string ownedSource = isPseudoElement ? hostSelector : selector;
            OfficeIMO.Html.Css.HtmlCssSelector? ownedSelector = null;
            try {
                var selectorOptions = new OfficeIMO.Html.Css.HtmlCssSelectorOptions { Namespaces = namespaceContext };
                ownedSelector = OfficeIMO.Html.Css.HtmlCssSelectorParser.Parse(ownedSource, selectorOptions).Selector;
                if (ownedSelector == null) {
                    ownedSelector = OfficeIMO.Html.Css.HtmlCssSelectorParser.ParseHybrid(ownedSource, selectorOptions).Selector;
                }
            } catch (HtmlLimitExceededException exception) when (exception.Owner == HtmlLimitOwners.CssSelector) {
                // The conversion stylesheet budget remains authoritative. Selectors outside the
                // standalone parser budget stay on the retained provider path.
            }
            OwnedSelector = ownedSelector;
            ProviderSelector = ownedSelector == null || ownedSelector.RequiresProviderMatching ? providerSelector : null;
            Specificity = ownedSelector != null && !ownedSelector.RequiresProviderMatching
                ? new Specificity(ownedSelector.Specificity.Ids, ownedSelector.Specificity.Classes, ownedSelector.Specificity.Types)
                : ProviderSelector != null
                    ? new Specificity(ProviderSelector.Specificity.Ids, ProviderSelector.Specificity.Classes, ProviderSelector.Specificity.Tags)
                    : specificity;
            Order = order;
            Declarations = new Dictionary<string, StyleDeclaration>(declarations, HtmlCssPropertyNameComparer.Instance);
            LayerOrder = layerOrder;
            LayerName = layerName;
            ContainerConditions = new List<ContainerRuleCondition>(containerConditions ?? Array.Empty<ContainerRuleCondition>()).AsReadOnly();
            CandidateKey = GetSelectorCandidateKey(selector);
        }

        /// <summary>Authored declarations that the style engine does not support, kept only for the conversion report.</summary>
        internal IReadOnlyList<IgnoredDeclaration>? IgnoredDeclarations { get; init; }

        /// <summary>Limits the rule to the shadow tree of its stylesheet, or to the page outside every shadow tree.</summary>
        internal void SetTree(string? tree) {
            _tree = tree;
            if (tree == null) return;
            MatchesComposedTree = HtmlShadowScope.MentionsHostOrSlotted(Selector);
            _selectsAnyTree = MatchesComposedTree && HtmlShadowScope.SelectsAcrossTrees(Selector.Substring(FindRightmostCompoundStart(Selector.TrimEnd())));
            // The page decides over what a shadow tree says about its host and slotted nodes, whatever the specificity.
            if (_selectsAnyTree) LayerOrder = LayerOrder?.InsideShadowTree() ?? CascadeLayerOrder.ShadowTree;
        }

        /// <summary>Whether the selector names the host or slotted nodes, so that its ancestors reach beyond the shadow tree.</summary>
        internal bool MatchesComposedTree { get; private set; }

        internal bool AppliesInTree(string? tree) => _selectsAnyTree || Order < 0 || string.Equals(_tree, tree, StringComparison.Ordinal);

        private string? _tree;
        private bool _selectsAnyTree;
        internal string Selector { get; }
        internal OfficeIMO.Html.Css.HtmlCssSelector? OwnedSelector { get; }
        internal AngleSharp.Css.Dom.ISelector? ProviderSelector { get; }
        internal Specificity Specificity { get; }
        internal int Order { get; }
        internal IReadOnlyDictionary<string, StyleDeclaration> Declarations { get; }
        internal CascadeLayerOrder? LayerOrder { get; private set; }
        internal string? LayerName { get; }
        internal IReadOnlyList<ContainerRuleCondition> ContainerConditions { get; }
        internal SelectorCandidateKey CandidateKey { get; }
        internal HtmlPseudoElementKind? PseudoElementKind { get; }
    }

    private enum SelectorCandidateKind {
        Universal,
        Tag,
        Class,
        Id
    }

    private readonly struct SelectorCandidateKey {
        internal SelectorCandidateKey(SelectorCandidateKind kind, string value) {
            Kind = kind;
            Value = value;
        }

        internal SelectorCandidateKind Kind { get; }
        internal string Value { get; }
    }

    internal sealed class CustomPropertyRegistration {
        internal CustomPropertyRegistration(string name, string syntax, bool inherits, string? initialValue) {
            Name = name;
            Syntax = syntax;
            Inherits = inherits;
            InitialValue = initialValue;
        }

        internal string Name { get; }
        internal string Syntax { get; }
        internal bool Inherits { get; }
        internal string? InitialValue { get; }
    }

    private sealed class ContainerRuleCondition {
        internal ContainerRuleCondition(string name, string condition) {
            Name = name;
            Condition = condition;
        }

        internal string Name { get; }
        internal string Condition { get; }
    }

    private sealed class ContainerQueryContext {
        internal ContainerQueryContext(
            IReadOnlyList<string> names,
            string type,
            double width,
            double? height,
            double fontSize,
            double inheritedFontSize,
            double rootFontSize,
            IReadOnlyDictionary<string, string> properties,
            HtmlFontSizeContext? fontSizeContext = null) {
            Names = names;
            Type = type;
            Width = width;
            Height = height;
            FontSize = fontSize;
            InheritedFontSize = inheritedFontSize;
            RootFontSize = rootFontSize;
            Properties = properties;
            FontSizeContext = fontSizeContext;
        }

        internal IReadOnlyList<string> Names { get; }
        internal string Type { get; }
        internal double Width { get; }
        internal double? Height { get; }
        internal double FontSize { get; }
        internal HtmlFontSizeContext? FontSizeContext { get; }
        internal double InheritedFontSize { get; }
        internal double RootFontSize { get; }
        internal IReadOnlyDictionary<string, string> Properties { get; }
    }

}
