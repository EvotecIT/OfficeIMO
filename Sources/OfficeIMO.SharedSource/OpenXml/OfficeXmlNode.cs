using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.OpenXml.Internal {
    /// <summary>An attribute of an <see cref="OfficeXmlNode"/>: namespace URI (empty for none), local name and value.</summary>
    internal readonly struct OfficeXmlAttribute {
        internal OfficeXmlAttribute(string namespaceUri, string localName, string value) {
            NamespaceUri = namespaceUri;
            LocalName = localName;
            Value = value;
        }

        internal string NamespaceUri { get; }
        internal string LocalName { get; }
        internal string Value { get; }
    }

    /// <summary>
    /// An element of a part held in OfficeIMO's own tree. Engine code reads and edits elements through this type only.
    /// </summary>
    /// <remarks>
    /// Children are elements only: text is read and written through <see cref="InnerText"/>, and comments and
    /// processing instructions are skipped. Namespaces are the fixed ids of <see cref="OfficeXmlNamespaces"/>; a namespace
    /// outside them is named by its URI.
    /// </remarks>
    internal readonly struct OfficeXmlNode : IEquatable<OfficeXmlNode> {
        private readonly OfficeXmlTree? _tree;
        private readonly int _node;

        internal OfficeXmlNode(OfficeXmlTree tree, int node) {
            _tree = node == OfficeXmlTree.NoNode ? null : tree;
            _node = node;
        }

        /// <summary>No element: what a lookup returns when nothing matches.</summary>
        internal static OfficeXmlNode None => default;

        internal bool IsNone => _tree == null;
        internal bool Exists => !IsNone;

        /// <summary>The tree that holds the element, or null for <see cref="None"/>.</summary>
        internal OfficeXmlTree? Tree => _tree;

        /// <summary>The element's node in <see cref="Tree"/>.</summary>
        internal int Node => _tree == null ? OfficeXmlTree.NoNode : _node;

        // ---- Name -----------------------------------------------------------------------------------------------

        internal string LocalName => _tree != null ? _tree.LocalNameOf(_node)
            : string.Empty;

        /// <summary>The fixed namespace id, or <see cref="OfficeXmlNamespaces.None"/> for a namespace outside them.</summary>
        internal int NamespaceId {
            get {
                if (_tree != null) {
                    int id = _tree.NamespaceOf(_node);
                    return OfficeXmlNamespaces.IsEcma376(id) ? id : OfficeXmlNamespaces.None;
                }
                return OfficeXmlNamespaces.None;
            }
        }

        internal string NamespaceUri => _tree != null ? _tree.Namespaces.GetUri(_tree.NamespaceOf(_node))
            : string.Empty;

        internal bool Is(int namespaceId, string localName) =>
            _tree != null ? _tree.IsElement(_node, namespaceId, localName)
            : false;

        internal bool Is(string namespaceUri, string localName) =>
            !IsNone && string.Equals(LocalName, localName, StringComparison.Ordinal) && string.Equals(NamespaceUri, namespaceUri, StringComparison.Ordinal);

        // ---- Navigation -----------------------------------------------------------------------------------------

        internal OfficeXmlNode Parent {
            get {
                if (_tree != null) return new OfficeXmlNode(_tree, _tree.ParentOf(_node));
                return default;
            }
        }

        internal OfficeXmlNode FirstChild {
            get {
                if (_tree != null) return new OfficeXmlNode(_tree, SkipToElement(_tree, _tree.FirstChildOf(_node), forward: true));
                return default;
            }
        }

        internal OfficeXmlNode LastChild {
            get {
                if (_tree != null) return new OfficeXmlNode(_tree, SkipToElement(_tree, _tree.LastChildOf(_node), forward: false));
                return default;
            }
        }

        internal OfficeXmlNode NextSibling {
            get {
                if (_tree != null) return new OfficeXmlNode(_tree, SkipToElement(_tree, _tree.NextSiblingOf(_node), forward: true));
                return default;
            }
        }

        internal OfficeXmlNode PreviousSibling {
            get {
                if (_tree != null) return new OfficeXmlNode(_tree, SkipToElement(_tree, _tree.PreviousSiblingOf(_node), forward: false));
                return default;
            }
        }

        private static int SkipToElement(OfficeXmlTree tree, int node, bool forward) {
            while (node != OfficeXmlTree.NoNode && tree.KindOf(node) != OfficeXmlTreeNodeKind.Element) {
                node = forward ? tree.NextSiblingOf(node) : tree.PreviousSiblingOf(node);
            }
            return node;
        }

        /// <summary>The first child element with this name, or <see cref="None"/>.</summary>
        internal OfficeXmlNode Child(int namespaceId, string localName) {
            if (_tree != null) return new OfficeXmlNode(_tree, _tree.FindChild(_node, namespaceId, localName));
            return default;
        }

        internal OfficeXmlNode Child(string namespaceUri, string localName) {
            for (OfficeXmlNode child = FirstChild; !child.IsNone; child = child.NextSibling) {
                if (child.Is(namespaceUri, localName)) return child;
            }
            return default;
        }

        /// <summary>The next sibling element with this name, or <see cref="None"/>.</summary>
        internal OfficeXmlNode NextSiblingNamed(int namespaceId, string localName) {
            if (_tree != null) return new OfficeXmlNode(_tree, _tree.FindNextSibling(_node, namespaceId, localName));
            for (OfficeXmlNode sibling = NextSibling; !sibling.IsNone; sibling = sibling.NextSibling) {
                if (sibling.Is(namespaceId, localName)) return sibling;
            }
            return default;
        }

        /// <summary>The child elements, in document order.</summary>
        internal ChildList Children() => new(this, OfficeXmlNamespaces.None, null);

        /// <summary>The child elements with this name, in document order.</summary>
        internal ChildList Children(int namespaceId, string localName) => new(this, namespaceId, localName);

        /// <summary>The elements with this name below this one, in document order.</summary>
        internal List<OfficeXmlNode> Descendants(int namespaceId, string localName) {
            var found = new List<OfficeXmlNode>();
            CollectDescendants(this, namespaceId, localName, found);
            return found;
        }

        /// <summary>
        /// Whether the element holds extension markup: an <c>extLst</c> in any namespace or an <c>mc:AlternateContent</c>.
        /// The SDK read what these hold as unknown elements, so searches for content don't look inside them.
        /// </summary>
        internal bool IsExtensionMarkup() =>
            LocalName == "extLst" || Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent");

        /// <summary>The elements with this name below this one, in document order, outside extension markup.</summary>
        internal List<OfficeXmlNode> ContentDescendants(int namespaceId, string localName) {
            var found = new List<OfficeXmlNode>();
            OfficeXmlNode current = FirstChild;
            while (!current.IsNone) {
                bool extension = current.IsExtensionMarkup();
                if (!extension && current.Is(namespaceId, localName)) found.Add(current);
                OfficeXmlNode next = extension ? default : current.FirstChild;
                if (next.IsNone) {
                    for (OfficeXmlNode up = current; !up.IsNone && up != this; up = up.Parent) {
                        next = up.NextSibling;
                        if (!next.IsNone) break;
                    }
                }
                current = next;
            }
            return found;
        }

        // Walks the subtree in document order without recursion, so deeply nested markup can't exhaust the stack.
        private static void CollectDescendants(OfficeXmlNode element, int namespaceId, string localName, List<OfficeXmlNode> found) {
            OfficeXmlNode current = element.FirstChild;
            while (!current.IsNone) {
                if (current.Is(namespaceId, localName)) found.Add(current);
                OfficeXmlNode next = current.FirstChild;
                if (next.IsNone) {
                    for (OfficeXmlNode up = current; !up.IsNone && up != element; up = up.Parent) {
                        next = up.NextSibling;
                        if (!next.IsNone) break;
                    }
                }
                current = next;
            }
        }

        /// <summary>Whether this element is <paramref name="ancestor"/> or inside it.</summary>
        internal bool IsInside(OfficeXmlNode ancestor) {
            for (OfficeXmlNode node = this; !node.IsNone; node = node.Parent) {
                if (node.Equals(ancestor)) return true;
            }
            return false;
        }

        /// <summary>The nearest ancestor with this name, this element included, or <see cref="None"/>.</summary>
        internal OfficeXmlNode AncestorOrSelf(int namespaceId, string localName) {
            for (OfficeXmlNode node = this; !node.IsNone; node = node.Parent) {
                if (node.Is(namespaceId, localName)) return node;
            }
            return default;
        }

        /// <summary>Whether the element is attached up to a part's root element.</summary>
        internal bool IsAttached {
            get {
                if (_tree != null) {
                    int node = _node;
                    while (_tree.ParentOf(node) != OfficeXmlTree.NoNode) node = _tree.ParentOf(node);
                    return node == _tree.Root;
                }
                return false;
            }
        }

        // ---- Attributes -----------------------------------------------------------------------------------------

        internal string? Attribute(string localName) => Attribute(OfficeXmlNamespaces.None, localName);

        /// <summary>The namespace a prefix is bound to at the element, or null when it is unbound or there is no element.</summary>
        internal string? LookupNamespace(string prefix) => _tree?.LookupNamespace(_node, prefix);

        internal string? Attribute(int namespaceId, string localName) =>
            _tree != null ? _tree.GetAttribute(_node, namespaceId, localName)
            : null;

        /// <summary>
        /// The element's attributes in document order, without namespace declarations. Markup compatibility attributes
        /// such as <c>mc:Ignorable</c> are included, as the SDK lists them.
        /// </summary>
        internal List<OfficeXmlAttribute> Attributes() {
            var attributes = new List<OfficeXmlAttribute>();
            CollectAttributes(attributes);
            return attributes;
        }

        /// <summary>Copies the attributes into a caller-owned list that can be reused across elements.</summary>
        internal void CollectAttributes(List<OfficeXmlAttribute> attributes) {
            if (_tree != null) {
                int count = _tree.AttributeCountOf(_node);
                for (int index = 0; index < count; index++) {
                    _tree.GetAttributeAt(_node, index, out int namespaceId, out string localName, out string value);
                    if (namespaceId == OfficeXmlNamespaces.Xmlns) continue;
                    string uri = namespaceId == OfficeXmlNamespaces.None ? string.Empty : _tree.Namespaces.GetUri(namespaceId);
                    attributes.Add(new OfficeXmlAttribute(uri, localName, value));
                }
            }
        }

        /// <summary>Whether the element has any attribute <see cref="Attributes"/> lists.</summary>
        internal bool HasAttributes {
            get {
                if (_tree != null) {
                    int count = _tree.AttributeCountOf(_node);
                    for (int index = 0; index < count; index++) {
                        _tree.GetAttributeAt(_node, index, out int namespaceId, out _, out _);
                        if (namespaceId != OfficeXmlNamespaces.Xmlns) return true;
                    }
                    return false;
                }
                return false;
            }
        }

        /// <summary>Declares <paramref name="prefix"/> for <paramref name="namespaceUri"/> on the element.</summary>
        internal void DeclareNamespace(string prefix, string namespaceUri) {
            if (_tree != null) _tree.DeclareNamespace(_node, prefix, namespaceUri);
            else throw new InvalidOperationException("There is no element to declare the namespace on.");
        }

        internal bool HasAttribute(string localName) => Attribute(OfficeXmlNamespaces.None, localName) != null;

        internal bool HasAttribute(int namespaceId, string localName) => Attribute(namespaceId, localName) != null;

        /// <summary>Sets an attribute; null removes it.</summary>
        internal void SetAttribute(string localName, string? value) => SetAttribute(OfficeXmlNamespaces.None, localName, value);

        /// <summary>Sets an attribute; null removes it.</summary>
        internal void SetAttribute(int namespaceId, string localName, string? value) {
            if (_tree != null) {
                if (value == null) _tree.RemoveAttribute(_node, namespaceId, localName);
                else _tree.SetAttribute(_node, namespaceId, localName, value);
            } else {
                throw new InvalidOperationException("There is no element to set the attribute on.");
            }
        }

        internal bool RemoveAttribute(string localName) => RemoveAttribute(OfficeXmlNamespaces.None, localName);

        internal bool RemoveAttribute(int namespaceId, string localName) {
            if (Attribute(namespaceId, localName) == null) return false;
            SetAttribute(namespaceId, localName, null);
            return true;
        }

        internal bool? BooleanAttribute(string localName) => OfficeXmlViewValues.ParseBoolean(Attribute(localName));
        internal int? Int32Attribute(string localName) => OfficeXmlViewValues.ParseInt32(Attribute(localName));
        internal uint? UInt32Attribute(string localName) => OfficeXmlViewValues.ParseUInt32(Attribute(localName));
        internal long? Int64Attribute(string localName) => OfficeXmlViewValues.ParseInt64(Attribute(localName));
        internal double? DoubleAttribute(string localName) => OfficeXmlViewValues.ParseDouble(Attribute(localName));

        internal void SetBooleanAttribute(string localName, bool? value) => SetAttribute(localName, OfficeXmlViewValues.Format(value));
        internal void SetInt32Attribute(string localName, int? value) => SetAttribute(localName, OfficeXmlViewValues.Format(value));
        internal void SetUInt32Attribute(string localName, uint? value) => SetAttribute(localName, OfficeXmlViewValues.Format(value));
        internal void SetInt64Attribute(string localName, long? value) => SetAttribute(localName, OfficeXmlViewValues.Format(value));
        internal void SetDoubleAttribute(string localName, double? value) => SetAttribute(localName, OfficeXmlViewValues.Format(value));

        // ---- Text -----------------------------------------------------------------------------------------------

        /// <summary>The text of the element and its descendants.</summary>
        internal string InnerText =>
            _tree != null ? _tree.GetDescendantText(_node)
            : string.Empty;

        /// <summary>Replaces the element's content with text, as for <c>a:t</c>.</summary>
        internal void SetInnerText(string text) {
            ArgumentNullException.ThrowIfNull(text);
            if (_tree != null) _tree.SetInnerText(_node, text);
            else throw new InvalidOperationException("There is no element to set the text of.");
        }

        /// <summary>The text of a child element, or null when there is no such child.</summary>
        internal string? ChildText(int namespaceId, string localName) {
            OfficeXmlNode child = Child(namespaceId, localName);
            return child.IsNone ? null : child.InnerText;
        }

        // ---- Structure ------------------------------------------------------------------------------------------

        /// <summary>
        /// Creates a detached element to fill and then insert under an element of this part. For an SDK element it is the
        /// SDK's typed class this element expects as its child, read again if it goes under another parent; one the SDK
        /// has no class for there is built in a small tree of its own and becomes an SDK element when it is inserted.
        /// </summary>
        internal OfficeXmlNode CreateElement(int namespaceId, string localName) {
            if (_tree != null) return new OfficeXmlNode(_tree, _tree.CreateElement(namespaceId, localName));
            OfficeXmlTree scratch = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), namespaceId, localName, 8);
            return new OfficeXmlNode(scratch, scratch.Root);
        }

        /// <summary>
        /// Creates a detached element in a namespace outside the fixed ones, written with <paramref name="prefix"/>. For an
        /// SDK element it is the SDK's typed class this element expects as its child, or an unknown element where the SDK
        /// has none, made directly rather than parsed from markup.
        /// </summary>
        internal OfficeXmlNode CreateElement(string namespaceUri, string localName, string prefix) {
            if (_tree != null) return new OfficeXmlNode(_tree, _tree.CreateElement(namespaceUri, localName, prefix));
            var table = new OfficeXmlNamespaces.Table();
            OfficeXmlTree scratch = OfficeXmlTree.Create(table, OfficeXmlNamespaces.None, "scratch", 8);
            int node = scratch.CreateElement(namespaceUri, localName, prefix);
            scratch.Append(scratch.Root, node);
            return new OfficeXmlNode(scratch, node);
        }

        /// <summary>Appends a detached element and returns it as it is now held under this element.</summary>
        internal OfficeXmlNode Append(OfficeXmlNode child) => InsertBefore(child, default);

        /// <summary>
        /// Inserts a detached element before <paramref name="reference"/>, or last when it is <see cref="None"/>, and
        /// returns it as it is now held under this element: the same node in the same tree, or a new element made from
        /// a copy of it otherwise.
        /// </summary>
        internal OfficeXmlNode InsertBefore(OfficeXmlNode child, OfficeXmlNode reference) {
            if (child.IsNone) throw new ArgumentException("There is no element to insert.", nameof(child));
            if (_tree != null) {
                int node;
                if (ReferenceEquals(child._tree, _tree)) {
                    node = child._node;
                } else {
                    node = _tree.ImportElement(child._tree!, child._node);
                }
                _tree.InsertBefore(_node, node, reference.Node);
                return new OfficeXmlNode(_tree, node);
            }
            throw new InvalidOperationException("There is no element to insert into.");
        }

        /// <summary>Inserts a parsed fragment without discarding comments or processing instructions.</summary>
        internal OfficeXmlNode InsertFragment(OfficeXmlTree fragment, OfficeXmlNode reference, OfficeXmlNode previous) {
            if (_tree != null) {
                int node = _tree.ImportFragment(fragment, fragment.Root);
                _tree.InsertBefore(_node, node, reference.Node);
                return new OfficeXmlNode(_tree, node);
            }
            throw new InvalidOperationException("There is no element to insert into.");
        }

        /// <summary>Inserts a detached element right after this one and returns it as it is now held.</summary>
        internal OfficeXmlNode InsertAfterSelf(OfficeXmlNode sibling) => Parent.InsertBefore(sibling, NextSibling);

        /// <summary>Inserts a detached element among the children in schema order and returns it as it is now held.</summary>
        internal OfficeXmlNode InsertOrdered(OfficeXmlNode child, OfficeXmlChildOrder order) {
            int rank = order.RankOf(child.NamespaceId, child.LocalName);
            OfficeXmlNode reference = default;
            if (rank >= 0) {
                // Unranked children, such as extensions or unknown elements, are skipped: the new element goes before
                // the first ranked sibling that follows it in schema order, or after the last ranked one, so unknown
                // markup keeps its place among its ranked neighbours as the SDK leaves it. With no ranked sibling at all,
                // the new element goes before the unranked ones, which are usually extensions that end the parent.
                OfficeXmlNode lastRanked = default, firstUnranked = default;
                for (OfficeXmlNode sibling = FirstChild; !sibling.IsNone; sibling = sibling.NextSibling) {
                    int siblingRank = order.RankOf(sibling.NamespaceId, sibling.LocalName);
                    if (siblingRank < 0) {
                        if (firstUnranked.IsNone) firstUnranked = sibling;
                        continue;
                    }
                    if (siblingRank > rank) {
                        reference = sibling;
                        break;
                    }
                    lastRanked = sibling;
                }
                if (reference.IsNone) reference = lastRanked.IsNone ? firstUnranked : lastRanked.NextSibling;
            }
            return InsertBefore(child, reference);
        }

        /// <summary>Adds a new empty child element in schema order and returns it.</summary>
        internal OfficeXmlNode AddOrdered(int namespaceId, string localName, OfficeXmlChildOrder order) {
            if (_tree != null) {
                int node = _tree.CreateElement(namespaceId, localName);
                _tree.InsertOrdered(_node, node, order);
                return new OfficeXmlNode(_tree, node);
            }
            return InsertOrdered(CreateElement(namespaceId, localName), order);
        }

        /// <summary>The child element with this name, created in schema order when it is missing.</summary>
        internal OfficeXmlNode GetOrAddChild(int namespaceId, string localName, OfficeXmlChildOrder order) {
            if (_tree != null) return new OfficeXmlNode(_tree, _tree.GetOrInsertChild(_node, namespaceId, localName, order));
            OfficeXmlNode child = Child(namespaceId, localName);
            return child.IsNone ? AddOrdered(namespaceId, localName, order) : child;
        }

        /// <summary>The child element with this name, created first among the children when it is missing.</summary>
        internal OfficeXmlNode GetOrPrependChild(int namespaceId, string localName) {
            OfficeXmlNode child = Child(namespaceId, localName);
            return child.IsNone ? InsertBefore(CreateElement(namespaceId, localName), FirstChild) : child;
        }

        /// <summary>Sets the text of a child element, creating it in schema order; null removes the child.</summary>
        internal void SetChildText(int namespaceId, string localName, string? value, OfficeXmlChildOrder order) {
            OfficeXmlNode child = Child(namespaceId, localName);
            if (value == null) {
                if (!child.IsNone) child.Remove();
                return;
            }
            if (child.IsNone) child = AddOrdered(namespaceId, localName, order);
            child.SetInnerText(value);
        }

        /// <summary>Detaches the element and its subtree.</summary>
        internal void Remove() {
            if (_tree != null) _tree.Remove(_node);
        }

        /// <summary>Preserves preceding comments and instructions when removing an element, and optionally keeps those inside an empty wrapper.</summary>
        internal void RemoveKeepingLeadingMarkup(bool keepEmptyElementMarkup = false) {
            if (_tree != null) {
                _tree.RemoveKeepingLeadingMarkup(_node, keepEmptyElementMarkup);
                return;
            }
            Remove();
        }

        /// <summary>Removes every child element with this name.</summary>
        internal void RemoveChildren(int namespaceId, string localName, bool keepLeadingMarkup = false) {
            OfficeXmlNode child = Child(namespaceId, localName);
            while (!child.IsNone) {
                OfficeXmlNode next = child.NextSiblingNamed(namespaceId, localName);
                if (keepLeadingMarkup) child.RemoveKeepingLeadingMarkup();
                else child.Remove();
                child = next;
            }
        }

        /// <summary>A detached deep copy of the element in the same part, optionally keeping comments and processing instructions.</summary>
        internal OfficeXmlNode Clone(bool preserveMarkup = false) {
            if (_tree != null) return new OfficeXmlNode(_tree, _tree.CloneElementKeepingPrefixes(_node, preserveMarkup));
            return default;
        }

        /// <summary>The element's markup as UTF-8, every prefix it uses declared on it.</summary>
        /// <summary>Returns the standalone element markup, keeping its comments and instructions.</summary>
        internal byte[] OuterXmlPreservingMarkup() =>
            _tree != null ? _tree.WriteFragment(_node) : OuterXml();

        /// <summary>Writes the standalone element markup to a stream, keeping its comments and instructions.</summary>
        internal void WriteOuterXmlPreservingMarkup(Stream target) {
            _tree?.WriteFragment(_node, target);
        }

        internal byte[] OuterXml() =>
            _tree != null ? _tree.WriteElement(_node)
            : Array.Empty<byte>();

        // ---- Identity -------------------------------------------------------------------------------------------

        public bool Equals(OfficeXmlNode other) =>
            ReferenceEquals(_tree, other._tree)
            && (_tree == null || _node == other._node);

        public override bool Equals(object? obj) => obj is OfficeXmlNode other && Equals(other);

        public override int GetHashCode() =>
            _tree != null ? (_tree.GetHashCode() * 397) ^ _node
            : 0;

        public static bool operator ==(OfficeXmlNode left, OfficeXmlNode right) => left.Equals(right);
        public static bool operator !=(OfficeXmlNode left, OfficeXmlNode right) => !left.Equals(right);

        /// <summary>Child elements, all of them or those of one name, enumerated without allocating.</summary>
        internal readonly struct ChildList {
            private readonly OfficeXmlNode _parent;
            private readonly int _namespaceId;
            private readonly string? _localName;

            internal ChildList(OfficeXmlNode parent, int namespaceId, string? localName) {
                _parent = parent;
                _namespaceId = namespaceId;
                _localName = localName;
            }

            public Enumerator GetEnumerator() => new(_parent, _namespaceId, _localName);

            internal int Count {
                get {
                    int count = 0;
                    foreach (OfficeXmlNode _ in this) count++;
                    return count;
                }
            }

            internal OfficeXmlNode First() {
                foreach (OfficeXmlNode child in this) return child;
                return default;
            }

            internal OfficeXmlNode Last() {
                OfficeXmlNode last = default;
                foreach (OfficeXmlNode child in this) last = child;
                return last;
            }

            internal List<OfficeXmlNode> ToList() {
                var list = new List<OfficeXmlNode>();
                foreach (OfficeXmlNode child in this) list.Add(child);
                return list;
            }

            internal struct Enumerator {
                private readonly OfficeXmlNode _parent;
                private readonly int _namespaceId;
                private readonly string? _localName;
                private OfficeXmlNode _current;
                private bool _started;

                internal Enumerator(OfficeXmlNode parent, int namespaceId, string? localName) {
                    _parent = parent;
                    _namespaceId = namespaceId;
                    _localName = localName;
                    _current = default;
                    _started = false;
                }

                public OfficeXmlNode Current => _current;

                public bool MoveNext() {
                    _current = _started ? _current.NextSibling : _parent.FirstChild;
                    _started = true;
                    while (!_current.IsNone && _localName != null && !_current.Is(_namespaceId, _localName)) _current = _current.NextSibling;
                    return !_current.IsNone;
                }
            }
        }
    }
}
