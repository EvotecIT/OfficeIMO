using AngleSharp.Dom;
using AngleSharp.Html.Dom;

namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    /// <summary>The elements of a document by tag, id and class, so that a selector is tried only where it can match.</summary>
    internal sealed class SelectorCandidateIndex {
        private readonly List<IElement> _all = new();
        private readonly Dictionary<string, List<IElement>> _tags = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, List<IElement>> _ids = new(StringComparer.Ordinal);
        private readonly Dictionary<string, List<IElement>> _classes = new(StringComparer.Ordinal);
        private readonly bool _quirksMode;

        internal SelectorCandidateIndex(IHtmlDocument document) {
            _quirksMode = UsesQuirksIdClassMatching(document);
            foreach (IElement element in document.QuerySelectorAll("*")) {
                _all.Add(element);
                Add(_tags, element.LocalName ?? element.TagName ?? string.Empty, element);
                if (!string.IsNullOrEmpty(element.Id)) Add(_ids, SelectorIdentityKey(element.Id!, _quirksMode), element);
                foreach (string name in GetClasses(element).Distinct(StringComparer.Ordinal)) Add(_classes, SelectorIdentityKey(name, _quirksMode), element);
            }
        }

        /// <summary>The elements that the last compound of a selector can match, in document order.</summary>
        internal IReadOnlyList<IElement> GetCandidates(string selector) {
            SelectorCandidateKey key = GetSelectorCandidateKey(selector);
            return key.Kind switch {
                SelectorCandidateKind.Tag => Find(_tags, key.Value),
                SelectorCandidateKind.Id => Find(_ids, SelectorIdentityKey(key.Value, _quirksMode)),
                SelectorCandidateKind.Class => Find(_classes, SelectorIdentityKey(key.Value, _quirksMode)),
                _ => _all
            };
        }

        private static IReadOnlyList<IElement> Find(Dictionary<string, List<IElement>> index, string key) =>
            index.TryGetValue(key, out List<IElement>? elements) ? elements : Array.Empty<IElement>();

        private static void Add(Dictionary<string, List<IElement>> index, string key, IElement element) {
            if (!index.TryGetValue(key, out List<IElement>? elements)) index.Add(key, elements = new List<IElement>());
            elements.Add(element);
        }
    }

    private sealed class DocumentSelectorPresence {
        private readonly HashSet<string> _tags = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _ids = new(StringComparer.Ordinal);
        private readonly HashSet<string> _classes = new(StringComparer.Ordinal);
        private readonly bool _quirksMode;
        internal bool HasShadowTrees { get; }

        internal DocumentSelectorPresence(IHtmlDocument document) {
            _quirksMode = UsesQuirksIdClassMatching(document);
            foreach (IElement element in document.QuerySelectorAll("*")) {
                _tags.Add(element.LocalName ?? element.TagName ?? string.Empty);
                HasShadowTrees |= element.HasAttribute(HtmlShadowScope.HostAttribute);
                string id = element.Id ?? string.Empty;
                if (id.Length > 0) _ids.Add(SelectorIdentityKey(id, _quirksMode));
                foreach (string name in GetClasses(element)) _classes.Add(SelectorIdentityKey(name, _quirksMode));
            }
        }

        internal bool CanMatch(string selector) {
            SelectorCandidateKey key = GetSelectorCandidateKey(selector);
            return key.Kind switch {
                SelectorCandidateKind.Tag => _tags.Contains(key.Value),
                SelectorCandidateKind.Id => _ids.Contains(SelectorIdentityKey(key.Value, _quirksMode)),
                SelectorCandidateKind.Class => _classes.Contains(SelectorIdentityKey(key.Value, _quirksMode)),
                _ => true
            };
        }
    }
}
