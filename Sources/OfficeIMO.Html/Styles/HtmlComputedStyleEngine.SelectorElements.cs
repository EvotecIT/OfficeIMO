using AngleSharp.Dom;

namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    // A style computation reads one stable document. Reuse its selector projections
    // within that operation only; a later computation must observe DOM changes.
    internal sealed class AngleSharpSelectorElementCache {
        private readonly OfficeIMO.Core.Internal.OfficeSegmentedDictionary<IElement, AngleSharpSelectorElement> _elements = new();
        /// <summary>Whether ancestors are those of the element's own tree rather than of the composed page.</summary>
        internal bool FollowsShadowTrees { get; init; }
        internal AngleSharpSelectorElement Get(IElement element) {
            if (!_elements.TryGetValue(element, out AngleSharpSelectorElement? projection)) {
                projection = new AngleSharpSelectorElement(element, this);
                _elements.Add(element, projection);
            }
            return projection;
        }
    }

    internal sealed class AngleSharpSelectorElement : OfficeIMO.Html.Css.IHtmlCssSelectorElement {
        private readonly IElement _element;
        private readonly AngleSharpSelectorElementCache _cache;
        private IReadOnlyList<OfficeIMO.Html.Css.HtmlCssSelectorAttributeValue>? _attributes;
        private IReadOnlyList<OfficeIMO.Html.Css.IHtmlCssSelectorElement>? _children;
        private AngleSharpSelectorElement? _parent;
        private bool _parentResolved;
        internal AngleSharpSelectorElement(IElement element, AngleSharpSelectorElementCache cache) { _element = element; _cache = cache; }
        public object Identity => _element;
        public string LocalName => _element.LocalName ?? _element.TagName ?? string.Empty;
        public string NamespaceUri => _element.NamespaceUri ?? string.Empty;
        public string Id => _element.Id ?? string.Empty;
        public bool IsQuirksMode => UsesQuirksIdClassMatching(_element.Owner);
        public OfficeIMO.Html.Css.IHtmlCssSelectorElement? ParentElement {
            get {
                if (_parentResolved) return _parent;
                IElement? parent = _cache.FollowsShadowTrees ? HtmlShadowScope.FindParentInTree(_element) : _element.ParentElement;
                _parent = parent == null ? null : _cache.Get(parent);
                _parentResolved = true;
                return _parent;
            }
        }
        public object? SiblingParentIdentity => _element.Parent;
        public IReadOnlyList<OfficeIMO.Html.Css.IHtmlCssSelectorElement> GetSiblingElements(
            Action? recordEvaluation,
            CancellationToken cancellationToken) => GetElements(_element.Parent, recordEvaluation, cancellationToken);
        public IReadOnlyList<OfficeIMO.Html.Css.IHtmlCssSelectorElement> GetChildElements(
            Action? recordEvaluation,
            CancellationToken cancellationToken) => _children ??= GetElements(_element, recordEvaluation, cancellationToken);
        private IReadOnlyList<OfficeIMO.Html.Css.IHtmlCssSelectorElement> GetElements(
            INode? parent,
            Action? recordEvaluation,
            CancellationToken cancellationToken) {
            var children = new List<OfficeIMO.Html.Css.IHtmlCssSelectorElement>();
            if (parent == null) return children;
            foreach (INode child in parent.ChildNodes) {
                cancellationToken.ThrowIfCancellationRequested();
                recordEvaluation?.Invoke();
                if (child is IElement element) children.Add(_cache.Get(element));
            }
            return children;
        }
        public bool IsDocumentElement => ReferenceEquals(_element.Owner?.DocumentElement, _element);
        public bool HasElementOrTextChild(Action? recordEvaluation, CancellationToken cancellationToken) {
            foreach (INode child in _element.ChildNodes) {
                cancellationToken.ThrowIfCancellationRequested();
                recordEvaluation?.Invoke();
                if (child is IElement) return true;
                if (child.NodeType == NodeType.Text && (child.TextContent ?? string.Empty).Length != 0) return true;
            }
            return false;
        }
        public bool HasClass(string name) => MatchesClass(_element, name);
        public IReadOnlyList<OfficeIMO.Html.Css.HtmlCssSelectorAttributeValue> Attributes => _attributes ??= _element.Attributes
            .Select(attribute => new OfficeIMO.Html.Css.HtmlCssSelectorAttributeValue(
                attribute.LocalName ?? attribute.Name, attribute.NamespaceUri ?? string.Empty, attribute.Value))
            .ToArray();
    }

}
