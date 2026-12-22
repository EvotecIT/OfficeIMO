using AngleSharp.Dom;

namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    /// <summary>
    /// Separates element and pseudo-element rules before matching so each selector consumes
    /// budget only for its own target. Every bucket keeps the same conservative token index
    /// and source order, including rules whose host selector must stay universal.
    /// </summary>
    private sealed class StyleRuleIndex {
        private readonly SelectorRuleBucket _elements;
        private readonly SelectorRuleBucket _positionDependent;
        private readonly bool _quirksMode;
        private readonly Dictionary<HtmlPseudoElementKind, SelectorRuleBucket> _pseudoElements =
            new Dictionary<HtmlPseudoElementKind, SelectorRuleBucket>();

        internal StyleRuleIndex(
            IEnumerable<StyleRule> rules,
            bool quirksMode,
            IReadOnlyDictionary<string, CustomPropertyRegistration>? customPropertyRegistrations = null) {
            CustomPropertyRegistrations = customPropertyRegistrations
                ?? new Dictionary<string, CustomPropertyRegistration>(HtmlCssPropertyNameComparer.Instance);
            _quirksMode = quirksMode;
            _elements = new SelectorRuleBucket(quirksMode);
            _positionDependent = new SelectorRuleBucket(quirksMode);
            foreach (StyleRule rule in rules) {
                if (!rule.PseudoElementKind.HasValue) {
                    if (!StyleSharingCache.IsPositionIndependent(rule.Selector)) _positionDependent.Add(rule);
                    _elements.Add(rule);
                    continue;
                }

                HtmlPseudoElementKind kind = rule.PseudoElementKind.Value;
                if (!_pseudoElements.TryGetValue(kind, out SelectorRuleBucket? bucket)) {
                    bucket = new SelectorRuleBucket(_quirksMode);
                    _pseudoElements[kind] = bucket;
                }
                bucket.Add(rule);
            }
            StyleSharing = new StyleSharingCache(_positionDependent);
        }

        internal IReadOnlyDictionary<string, CustomPropertyRegistration> CustomPropertyRegistrations { get; }
        internal ComputedStyleReuseCache ComputedReuse { get; } = new();
        internal ContainerGeometryReuseCache ContainerGeometryReuse { get; } = new();
        internal DeclarationSyntaxReuseCache DeclarationSyntaxReuse { get; } = new();
        internal StyleSharingCache StyleSharing { get; }

        internal IReadOnlyList<StyleRule> GetCandidates(IElement element) => _elements.GetCandidates(element);

        internal IReadOnlyList<StyleRule> GetPseudoCandidates(IElement element, HtmlPseudoElementKind kind) =>
            _pseudoElements.TryGetValue(kind, out SelectorRuleBucket? bucket)
                ? bucket.GetCandidates(element)
                : Array.Empty<StyleRule>();
    }

    /// <summary>Indexes each rule by one required token from its rightmost host compound.</summary>
    private sealed class SelectorRuleBucket {
        private readonly List<StyleRule> _universal = new List<StyleRule>();
        private readonly Dictionary<string, List<StyleRule>> _tags = new Dictionary<string, List<StyleRule>>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, List<StyleRule>> _classes = new Dictionary<string, List<StyleRule>>(StringComparer.Ordinal);
        private readonly Dictionary<string, List<StyleRule>> _ids = new Dictionary<string, List<StyleRule>>(StringComparer.Ordinal);
        private readonly bool _quirksMode;

        internal SelectorRuleBucket(bool quirksMode) { _quirksMode = quirksMode; }

        internal void Add(StyleRule rule) {
            switch (rule.CandidateKey.Kind) {
                case SelectorCandidateKind.Tag:
                    Add(_tags, rule.CandidateKey.Value, rule);
                    break;
                case SelectorCandidateKind.Class:
                    Add(_classes, SelectorIdentityKey(rule.CandidateKey.Value, _quirksMode), rule);
                    break;
                case SelectorCandidateKind.Id:
                    Add(_ids, SelectorIdentityKey(rule.CandidateKey.Value, _quirksMode), rule);
                    break;
                default:
                    _universal.Add(rule);
                    break;
            }
        }

        /// <summary>Returns whether any rule could match the element; no rule can when this is false.</summary>
        internal bool HasCandidates(IElement element) {
            if (_universal.Count > 0 || _tags.ContainsKey(element.LocalName ?? element.TagName ?? string.Empty)) return true;
            if (_ids.Count > 0 && element.Id is { Length: > 0 } id && _ids.ContainsKey(SelectorIdentityKey(id, _quirksMode))) return true;
            if (_classes.Count > 0) {
                foreach (string className in element.ClassList) {
                    if (_classes.ContainsKey(SelectorIdentityKey(className, _quirksMode))) return true;
                }
            }
            return false;
        }

        internal IReadOnlyList<StyleRule> GetCandidates(IElement element) {
            var candidates = new List<StyleRule>(_universal.Count + 8);
            candidates.AddRange(_universal);
            AddMatches(_tags, element.LocalName ?? element.TagName ?? string.Empty, candidates);
            string? id = element.Id;
            if (!string.IsNullOrEmpty(id)) AddMatches(_ids, SelectorIdentityKey(id!, _quirksMode), candidates);
            HashSet<string>? matchedClasses = _quirksMode ? new HashSet<string>(StringComparer.Ordinal) : null;
            foreach (string className in element.ClassList) {
                string key = SelectorIdentityKey(className, _quirksMode);
                if (matchedClasses == null || matchedClasses.Add(key)) AddMatches(_classes, key, candidates);
            }
            if (candidates.Count > 1) candidates.Sort((left, right) => left.Order.CompareTo(right.Order));
            return candidates;
        }

        private static void Add(Dictionary<string, List<StyleRule>> index, string key, StyleRule rule) {
            if (!index.TryGetValue(key, out List<StyleRule>? rules)) {
                rules = new List<StyleRule>();
                index[key] = rules;
            }
            rules.Add(rule);
        }

        private static void AddMatches(Dictionary<string, List<StyleRule>> index, string key, ICollection<StyleRule> candidates) {
            if (index.TryGetValue(key, out List<StyleRule>? rules)) {
                foreach (StyleRule rule in rules) candidates.Add(rule);
            }
        }
    }
}
