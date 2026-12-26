using System.Xml;

namespace OfficeIMO.Core.Internal {
    /// <summary>Enforces structural XML limits before a consumer materializes each node.</summary>
    internal sealed class OfficeXmlLimitingReader : XmlReader, IXmlLineInfo {
        // LINQ to XML walks every ancestor while it adds a node, so loading takes time proportional to the depth,
        // and cloning a very deep tree overflows the stack.
        internal const int DefaultMaxDepth = 256;

        // LINQ to XML hashes the whole namespace URI whenever it differs from the previous name's.
        private const int MaxNamespaceLength = 2048;

        private readonly XmlReader _inner;
        private readonly string _formatName;
        private readonly int _maxDepth;
        private readonly int _maxElements;
        private readonly long _maxMaterializedNodes;
        private readonly int _maxAttributes;
        private readonly string? _scopedElementLocalName;
        private readonly string? _scopedElementNamespaceUri;
        private readonly int _maxScopedElements;
        private readonly string? _scopedLimitName;
        private readonly CancellationToken _cancellationToken;
        private int _elements;
        private long _materializedNodes;
        private int _scopedElements;
        private long _attributes;
        private long _recordNodes;
        private long _maxRecordNodes = long.MaxValue;
        private int _recordDepth;

        internal OfficeXmlLimitingReader(
            XmlReader inner,
            string formatName,
            int maxDepth,
            int maxElements,
            int maxAttributes,
            CancellationToken cancellationToken,
            string? scopedElementLocalName = null,
            string? scopedElementNamespaceUri = null,
            int maxScopedElements = int.MaxValue,
            string? scopedLimitName = null) {
            _inner = inner ?? throw new ArgumentNullException(nameof(inner));
            _formatName = formatName ?? throw new ArgumentNullException(nameof(formatName));
            _maxDepth = maxDepth;
            _maxElements = maxElements;
            _maxMaterializedNodes = 4L * maxElements;
            _maxAttributes = maxAttributes;
            _cancellationToken = cancellationToken;
            _scopedElementLocalName = scopedElementLocalName;
            _scopedElementNamespaceUri = scopedElementNamespaceUri;
            _maxScopedElements = maxScopedElements;
            _scopedLimitName = scopedLimitName;
        }

        /// <summary>Bounds only what makes loading into LINQ to XML disproportionate to the size of the source.</summary>
        internal static OfficeXmlLimitingReader Create(XmlReader inner, string formatName,
            CancellationToken cancellationToken = default, int maxDepth = DefaultMaxDepth) =>
            new(inner, formatName, maxDepth, int.MaxValue, int.MaxValue, cancellationToken);

        /// <summary>
        /// Bounds the nodes and attributes inside the current element until the next call, for a loader that keeps one record at a
        /// time. A loader also reads the node after the element, which does not count. Reading can go on after the limit was
        /// reached, so the rest of the record can be skipped.
        /// </summary>
        internal void BeginRecord(long maxNodes) {
            _recordNodes = 0;
            _maxRecordNodes = maxNodes;
            _recordDepth = _inner.Depth;
        }

        /// <summary>Nodes and attributes inside the element of <see cref="BeginRecord"/>.</summary>
        internal long RecordNodes => _recordNodes;

        /// <summary>Whether the last failure was the limit of <see cref="BeginRecord"/>.</summary>
        internal bool IsRecordTooLarge => _recordNodes > _maxRecordNodes;

        public override int AttributeCount => _inner.AttributeCount;
        public override string BaseURI => _inner.BaseURI;
        public override bool CanResolveEntity => _inner.CanResolveEntity;
        public override int Depth => _inner.Depth;
        public override bool EOF => _inner.EOF;
        public override bool HasValue => _inner.HasValue;
        public override bool IsEmptyElement => _inner.IsEmptyElement;
        public override string LocalName => _inner.LocalName;
        public override string NamespaceURI {
            get {
                string value = _inner.NamespaceURI;
                return value.Length <= MaxNamespaceLength ? value : throw Limit(nameof(MaxNamespaceLength));
            }
        }
        public override XmlNameTable NameTable => _inner.NameTable;
        public override XmlNodeType NodeType => _inner.NodeType;
        public override string Prefix => _inner.Prefix;
        public override char QuoteChar => _inner.QuoteChar;
        public override ReadState ReadState => _inner.ReadState;
        public override string Value => _inner.Value;
        public override string XmlLang => _inner.XmlLang;
        public override XmlSpace XmlSpace => _inner.XmlSpace;

        public int LineNumber => (_inner as IXmlLineInfo)?.LineNumber ?? 0;
        public int LinePosition => (_inner as IXmlLineInfo)?.LinePosition ?? 0;
        public bool HasLineInfo() => (_inner as IXmlLineInfo)?.HasLineInfo() == true;

        public override string GetAttribute(int i) => _inner.GetAttribute(i);
        public override string? GetAttribute(string name) => _inner.GetAttribute(name);
        public override string? GetAttribute(string name, string? namespaceURI) => _inner.GetAttribute(name, namespaceURI);
        public override string? LookupNamespace(string prefix) => _inner.LookupNamespace(prefix);
        public override bool MoveToAttribute(string name) => _inner.MoveToAttribute(name);
        public override bool MoveToAttribute(string name, string? ns) => _inner.MoveToAttribute(name, ns);
        public override void MoveToAttribute(int i) => _inner.MoveToAttribute(i);
        public override bool MoveToElement() => _inner.MoveToElement();
        public override bool MoveToFirstAttribute() => _inner.MoveToFirstAttribute();
        public override bool MoveToNextAttribute() => _inner.MoveToNextAttribute();
        public override bool ReadAttributeValue() => _inner.ReadAttributeValue();
        public override void ResolveEntity() => _inner.ResolveEntity();

        public override bool Read() {
            _cancellationToken.ThrowIfCancellationRequested();
            bool result = _inner.Read();
            if (!result) return false;
            if (IsMaterializedNode(_inner.NodeType)) {
                if (++_materializedNodes > _maxMaterializedNodes) throw Limit("MaxMaterializedNodes", limitName: "MaxElements");
                if (_inner.Depth > _recordDepth) {
                    _recordNodes += 1L + (_inner.NodeType == XmlNodeType.Element ? _inner.AttributeCount : 0);
                    if (IsRecordTooLarge) throw Limit("MaxRecordNodes");
                }
            }
            if (_inner.NodeType != XmlNodeType.Element) return true;
            if (_inner.Depth > _maxDepth) throw Limit("MaxDepth");
            if (++_elements > _maxElements) throw Limit("MaxElements");
            _attributes += _inner.AttributeCount;
            if (_attributes > _maxAttributes) throw Limit("MaxAttributes");
            if (_scopedElementLocalName != null &&
                string.Equals(_inner.LocalName, _scopedElementLocalName, StringComparison.Ordinal) &&
                string.Equals(_inner.NamespaceURI, _scopedElementNamespaceUri ?? string.Empty, StringComparison.Ordinal) &&
                ++_scopedElements > _maxScopedElements) {
                throw Limit(_scopedLimitName ?? "MaxScopedElements");
            }
            return true;
        }

        private static bool IsMaterializedNode(XmlNodeType type) =>
            type is XmlNodeType.Element or XmlNodeType.Text or XmlNodeType.CDATA or
                XmlNodeType.Comment or XmlNodeType.ProcessingInstruction or
                XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace;

        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }

        // Shared code: the loader puts its own name on the limit. The node budget is four times MaxElements, so raising
        // MaxElements is what lifts it.
        private OfficeLimitExceededException Limit(string name, string? limitName = null) =>
            new(OfficeLimitOwners.Office, limitName ?? name, null, message: _formatName + " input exceeds " + name + ".");
    }
}
