using System.Collections;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>Child elements, read lazily. A <c>foreach</c> over the sequence allocates nothing.</summary>
internal readonly struct WordChildSequence : IEnumerable<OfficeXmlNode> {
    private readonly OfficeXmlNode _element;
    private readonly int _namespaceId;
    private readonly string? _localName;

    /// <summary>Reads every child, or only those with the name when <paramref name="localName"/> is given.</summary>
    internal WordChildSequence(OfficeXmlNode element, int namespaceId = 0, string? localName = null) {
        _element = element;
        _namespaceId = namespaceId;
        _localName = localName;
    }

    public Enumerator GetEnumerator() => new(_element, _namespaceId, _localName);
    IEnumerator<OfficeXmlNode> IEnumerable<OfficeXmlNode>.GetEnumerator() => GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    internal struct Enumerator : IEnumerator<OfficeXmlNode> {
        private readonly OfficeXmlNode _element;
        private readonly int _namespaceId;
        private readonly string? _localName;
        private bool _started;

        internal Enumerator(OfficeXmlNode element, int namespaceId, string? localName) {
            _element = element;
            _namespaceId = namespaceId;
            _localName = localName;
            _started = false;
            Current = default;
        }

        public OfficeXmlNode Current { get; private set; }
        readonly object IEnumerator.Current => Current;

        public bool MoveNext() {
            if (_started && Current.IsNone) return false;
            // The next sibling is read on the way to it, so an edit made while the loop holds a child is seen.
            OfficeXmlNode child = _started ? Current.NextSibling : _element.FirstChild;
            _started = true;
            while (_localName != null && !child.IsNone && !child.Is(_namespaceId, _localName)) child = child.NextSibling;
            Current = child;
            return !child.IsNone;
        }

        public readonly void Reset() => throw new NotSupportedException();
        public readonly void Dispose() { }
    }
}

/// <summary>The ancestors of an element, nearest first. A <c>foreach</c> over the sequence allocates nothing.</summary>
internal readonly struct WordAncestorSequence : IEnumerable<OfficeXmlNode> {
    private readonly OfficeXmlNode _element;

    internal WordAncestorSequence(OfficeXmlNode element) => _element = element;

    public Enumerator GetEnumerator() => new(_element);
    IEnumerator<OfficeXmlNode> IEnumerable<OfficeXmlNode>.GetEnumerator() => GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    internal struct Enumerator : IEnumerator<OfficeXmlNode> {
        internal Enumerator(OfficeXmlNode element) => Current = element;

        public OfficeXmlNode Current { get; private set; }
        readonly object IEnumerator.Current => Current;

        public bool MoveNext() {
            if (Current.IsNone) return false;
            Current = Current.Parent;
            return !Current.IsNone;
        }

        public readonly void Reset() => throw new NotSupportedException();
        public readonly void Dispose() { }
    }
}

/// <summary>
/// The elements below an element, depth first in document order. A <c>foreach</c> over the sequence allocates nothing.
/// </summary>
internal readonly struct WordDescendantSequence : IEnumerable<OfficeXmlNode> {
    private readonly OfficeXmlNode _element;
    private readonly bool _excludeUnknownContent;

    internal WordDescendantSequence(OfficeXmlNode element, bool excludeUnknownContent) {
        _element = element;
        _excludeUnknownContent = excludeUnknownContent;
    }

    public Enumerator GetEnumerator() => new(_element, _excludeUnknownContent);
    IEnumerator<OfficeXmlNode> IEnumerable<OfficeXmlNode>.GetEnumerator() => GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    internal struct Enumerator : IEnumerator<OfficeXmlNode> {
        private readonly OfficeXmlNode _element;
        private readonly bool _excludeUnknownContent;
        private bool _started;

        internal Enumerator(OfficeXmlNode element, bool excludeUnknownContent) {
            _element = element;
            _excludeUnknownContent = excludeUnknownContent;
            _started = false;
            Current = default;
        }

        public OfficeXmlNode Current { get; private set; }
        readonly object IEnumerator.Current => Current;

        public bool MoveNext() {
            if (_started && Current.IsNone) return false;
            OfficeXmlNode node = _started ? After(Current, enter: true) : _element.FirstChild;
            _started = true;
            while (!node.IsNone && _excludeUnknownContent && (node.LocalName == "extLst" || !WordXml.IsWordStoryMarkup(node)))
                node = After(node, enter: false);
            Current = node;
            return !node.IsNone;
        }

        private readonly OfficeXmlNode After(OfficeXmlNode node, bool enter) {
            OfficeXmlNode next = enter ? node.FirstChild : default;
            while (next.IsNone && !node.IsNone && !node.Equals(_element)) {
                next = node.NextSibling;
                node = node.Parent;
            }
            return next;
        }

        public readonly void Reset() => throw new NotSupportedException();
        public readonly void Dispose() { }
    }
}
