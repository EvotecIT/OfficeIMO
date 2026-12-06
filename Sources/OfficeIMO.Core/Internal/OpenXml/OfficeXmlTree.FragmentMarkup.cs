namespace OfficeIMO.Core.Internal.OpenXml;

internal sealed partial class OfficeXmlTree {
    private Dictionary<int, byte[]>? _fragmentLeadingMarkup;
    private Dictionary<int, byte[]>? _fragmentTrailingMarkup;

    /// <summary>Creates a standalone fragment with the same namespace table and element namespace preference.</summary>
    internal OfficeXmlTree CreateFragment(int namespaceId, string localName, int capacity) {
        OfficeXmlTree fragment = NewFragment(capacity);
        fragment.Root = fragment.CreateElement(namespaceId, localName);
        return fragment;
    }

    private OfficeXmlTree NewFragment(int capacity) =>
        new(Namespaces, capacity, capacity) { _elementNamespaceName = _elementNamespaceName };

    /// <summary>Copies a parsed fragment into a tree that shares its namespaces, including its comments and instructions.</summary>
    internal int ImportFragment(OfficeXmlTree source, int element) {
        if (!ReferenceEquals(source.Namespaces, Namespaces)) throw new ArgumentException("The trees must share their namespace table.", nameof(source));
        int copy = ImportOrClone(source, element, source.Namespaces.GetName(source._nodes[element].Name));
        PreserveFragmentBindings(source, element, copy);
        PreserveFragmentGaps(source, element, copy);
        return copy;
    }

    /// <summary>Copies an element into a standalone tree with its comments, instructions and inherited compatibility prefixes.</summary>
    internal OfficeXmlTree CopyFragment(int element) {
        OfficeXmlTree fragment = NewFragment(32);
        fragment.Root = fragment.ImportFragment(this, element);
        return fragment;
    }

    /// <summary>Writes a standalone element with its comments, instructions and inherited compatibility prefixes.</summary>
    internal byte[] WriteFragment(int element) {
        OfficeXmlTree fragment = CopyFragment(element);
        return fragment.WriteElement(fragment.Root);
    }

    /// <summary>
    /// Writes a standalone element with its comments, instructions and inherited compatibility prefixes to a stream, as
    /// <see cref="WriteFragment(int)"/> does.
    /// </summary>
    internal void WriteFragment(int element, Stream target) {
        // A root built in memory has no ancestors to inherit from and no source spelling to normalize, so a copy would
        // write the same markup. A parsed root keeps its spelling, such as an empty element's end tag, which a copy drops.
        OfficeXmlTree tree = element == Root && _sourceNodeCount == 0 && CarriedBindingsOf(element) == null ? this : CopyFragment(element);
        var writer = new OfficeXmlUtf8Writer(4096) { Target = target };
        writer.ResetScope();
        tree.WriteNode(writer, tree.Root);
        writer.Flush();
    }

    /// <summary>Moves an element within the tree together with the comments and instructions before it.</summary>
    internal void MoveWithLeadingMarkup(int node, int destination, int before = NoNode) {
        byte[]? leading = FragmentGap(node, leading: true);
        Remove(node);
        InsertBefore(destination, node, before);
        if (leading != null) SetFragmentLeadingMarkup(node, leading);
    }

    /// <summary>
    /// The raw markup (comments, instructions, whitespace) written before a node or, with <paramref name="leading"/> false,
    /// before an element's end tag; null when there is none.
    /// </summary>
    internal byte[]? MarkupGap(int node, bool leading) => FragmentGap(node, leading);

    /// <summary>Replaces the raw markup written before a node or, with <paramref name="leading"/> false, before an element's end tag.</summary>
    internal void SetMarkupGap(int node, bool leading, byte[]? markup) {
        if (leading) {
            if (node < _sourceNodeCount) _spans[node].GapStart = -1;
            if (markup == null) _fragmentLeadingMarkup?.Remove(node);
            else (_fragmentLeadingMarkup ??= new Dictionary<int, byte[]>())[node] = markup;
            int parent = ParentOf(node);
            if (parent != NoNode) MarkChanged(parent, ContentChanged);
        } else {
            if (node < _sourceNodeCount) _spans[node].TrailingGapStart = _spans[node].EndTagStart;
            if (markup == null) _fragmentTrailingMarkup?.Remove(node);
            else (_fragmentTrailingMarkup ??= new Dictionary<int, byte[]>())[node] = markup;
            MarkChanged(node, ContentChanged);
        }
    }

    /// <summary>Whether an element has a comment or processing instruction between its direct children.</summary>
    internal bool HasFragmentAnnotations(int element) {
        if (ContainsMarkup(FragmentGap(element, leading: false))) return true;
        for (int child = FirstChildOf(element); child != NoNode; child = NextSiblingOf(child)) {
            if (ContainsMarkup(FragmentGap(child, leading: true))) return true;
        }
        return false;

        static bool ContainsMarkup(byte[]? gap) => gap != null && Array.IndexOf(gap, (byte)'<') >= 0;
    }

    /// <summary>Changes the URI spelling of a namespace in a fragment, keeping prefixes and markup.</summary>
    internal void RemapNamespaceUri(int sourceUri, int targetUri) {
        string uri = Namespaces.GetUriById(targetUri);
        for (int node = 0; node < _nodeCount; node++) {
            ref Node element = ref _nodes[node];
            if (element.Kind != OfficeXmlTreeNodeKind.Element) continue;

            int mappedName = RemapName(element.Name);
            bool changed = mappedName != element.Name;
            element.Name = mappedName;
            int end = element.AttrFirst + element.AttrCount;
            for (int index = element.AttrFirst; index < end; index++) {
                ref Attr attribute = ref _attrs[index];
                if (attribute.DeclaredUri == sourceUri) {
                    attribute.DeclaredUri = targetUri;
                    attribute.Value = uri;
                    attribute.Changed = true;
                    changed = true;
                }

                mappedName = RemapName(attribute.Name);
                changed |= mappedName != attribute.Name;
                attribute.Name = mappedName;
            }

            if (CarriedBindingsOf(node) is { } bindings) {
                for (int index = 0; index < bindings.Count; index++) {
                    CarriedBinding binding = bindings[index];
                    if (binding.UriId != sourceUri) continue;
                    bindings[index] = new CarriedBinding(binding.Prefix, binding.NamespaceId, targetUri);
                    changed = true;
                }
            }
            if (changed) MarkChanged(node, StartTagChanged);
        }

        int RemapName(int id) {
            OfficeXmlName name = Namespaces.GetName(id);
            return name.UriId == sourceUri
                ? Namespaces.GetNameId(name.LocalName, name.Prefix, name.NamespaceId, targetUri)
                : id;
        }
    }

    /// <summary>Removes a node while retaining the markup outside it at the same position within its parent.</summary>
    internal void RemoveKeepingAdjacentMarkup(int element) {
        int parent = ParentOf(element);
        if (parent == NoNode) throw new InvalidOperationException("The root cannot be removed.");
        int next = NextSiblingOf(element);
        byte[]? leading = FragmentGap(element, leading: true);
        if (leading != null) {
            int anchor = next == NoNode ? parent : next;
            byte[]? remaining = FragmentGap(anchor, leading: next != NoNode);
            leading = JoinMarkup(leading, remaining)!;
            if (next == NoNode) {
                if (anchor < _sourceNodeCount) _spans[anchor].TrailingGapStart = _spans[anchor].EndTagStart;
                (_fragmentTrailingMarkup ??= new Dictionary<int, byte[]>())[anchor] = leading;
            } else {
                if (anchor < _sourceNodeCount) _spans[anchor].GapStart = -1;
                (_fragmentLeadingMarkup ??= new Dictionary<int, byte[]>())[anchor] = leading;
            }
        }
        Remove(element);
    }

    /// <summary>Inserts a node after the raw markup that immediately precedes the insertion point.</summary>
    internal void InsertAfterAdjacentMarkup(int parent, int child, int reference) {
        InsertBefore(parent, child, reference);
        bool leading = reference != NoNode;
        int anchor = leading ? reference : parent;
        byte[]? markup = FragmentGap(anchor, leading);
        if (markup == null) return;

        if (leading) {
            if (anchor < _sourceNodeCount) _spans[anchor].GapStart = -1;
            _fragmentLeadingMarkup?.Remove(anchor);
        } else {
            if (anchor < _sourceNodeCount) _spans[anchor].TrailingGapStart = _spans[anchor].EndTagStart;
            _fragmentTrailingMarkup?.Remove(anchor);
        }
        (_fragmentLeadingMarkup ??= new Dictionary<int, byte[]>())[child] = markup;
    }

    /// <summary>Promotes selected children and the raw markup between children, replacing their wrapper.</summary>
    internal List<int> PromoteChildren(int element, Func<int, bool> promote) {
        int parent = ParentOf(element);
        if (parent == NoNode) throw new InvalidOperationException("The root cannot be removed.");
        var moved = new List<int>();
        using var betweenChildren = new MemoryStream();
        for (int child = FirstChildOf(element); child != NoNode;) {
            int next = NextSiblingOf(child);
            byte[]? leading = FragmentGap(child, leading: true);
            if (leading != null) betweenChildren.Write(leading, 0, leading.Length);
            if (promote(child)) {
                Remove(child);
                InsertAfterAdjacentMarkup(parent, child, element);
                if (betweenChildren.Length > 0) {
                    byte[]? before = FragmentGap(child, leading: true);
                    (_fragmentLeadingMarkup ??= new Dictionary<int, byte[]>())[child] = JoinMarkup(before, betweenChildren.ToArray())!;
                    betweenChildren.SetLength(0);
                }
                moved.Add(child);
            }
            child = next;
        }

        byte[]? tail = JoinMarkup(betweenChildren.Length > 0 ? betweenChildren.ToArray() : null, FragmentGap(element, leading: false));
        if (tail != null) {
            byte[]? before = FragmentGap(element, leading: true);
            (_fragmentLeadingMarkup ??= new Dictionary<int, byte[]>())[element] = JoinMarkup(before, tail)!;
        }
        RemoveKeepingAdjacentMarkup(element);
        return moved;
    }

    private static byte[]? JoinMarkup(byte[]? first, byte[]? second) {
        if (first == null) return second;
        if (second == null) return first;
        var joined = new byte[checked(first.Length + second.Length)];
        Buffer.BlockCopy(first, 0, joined, 0, first.Length);
        Buffer.BlockCopy(second, 0, joined, first.Length, second.Length);
        return joined;
    }

    /// <summary>Whether comments or instructions remain after the last child of this element.</summary>
    internal bool HasTrailingMarkup(int element) => HasAdjacentMarkup(element, leading: false);

    /// <summary>Whether comments or instructions precede this element in its parent.</summary>
    internal bool HasLeadingMarkup(int element) => HasAdjacentMarkup(element, leading: true);

    private bool HasAdjacentMarkup(int element, bool leading) {
        Dictionary<int, byte[]>? fragments = leading ? _fragmentLeadingMarkup : _fragmentTrailingMarkup;
        if (fragments?.TryGetValue(element, out byte[]? fragment) == true) {
            return Array.IndexOf(fragment, (byte)'<') >= 0;
        }
        if (_source == null || element >= _sourceNodeCount) return false;
        ref Span span = ref _spans[element];
        int start = leading ? span.GapStart : span.TrailingGapStart;
        int end = leading ? span.StartTagStart : span.EndTagStart;
        return start >= 0 && end > start && Array.IndexOf(_source, (byte)'<', start, end - start) >= 0;
    }

    /// <summary>Removes a wrapper while retaining its children and all source markup between them.</summary>
    internal void UnwrapElement(int element) {
        int parent = ParentOf(element);
        int nextSibling = NextSiblingOf(element);
        byte[]? pending = FragmentGap(element, leading: true);
        for (int child = FirstChildOf(element); child != NoNode;) {
            int next = NextSiblingOf(child);
            byte[]? leading = JoinMarkup(pending, FragmentGap(child, leading: true));
            Remove(child);
            InsertBefore(parent, child, element);
            if (leading != null) SetFragmentLeadingMarkup(child, leading);
            pending = null;
            child = next;
        }
        pending = JoinMarkup(pending, FragmentGap(element, leading: false));
        Remove(element);
        if (pending == null) return;

        if (nextSibling != NoNode) {
            SetFragmentLeadingMarkup(nextSibling, JoinMarkup(pending, FragmentGap(nextSibling, leading: true))!);
        } else {
            var trailing = _fragmentTrailingMarkup ??= new Dictionary<int, byte[]>();
            trailing.TryGetValue(parent, out byte[]? existing);
            trailing[parent] = JoinMarkup(pending, existing)!;
        }
    }

    private void SetFragmentLeadingMarkup(int node, byte[] markup) {
        if (node < _sourceNodeCount) _spans[node].GapStart = -1;
        (_fragmentLeadingMarkup ??= new Dictionary<int, byte[]>())[node] = markup;
    }

    private void PreserveFragmentBindings(OfficeXmlTree source, int element, int copy) {
        HashSet<string>? prefixes = null;
        source.CollectCompatibilityPrefixes(element, ref prefixes);
        if (prefixes == null) return;
        foreach (string prefix in prefixes) {
            if (prefix.Length != 0 && FindAttribute(copy, OfficeXmlNamespaces.Xmlns, prefix) < 0
                && source.TryFindBinding(element, prefix, out _, out int uri) && uri != OfficeXmlNamespaces.None) {
                DeclareNamespace(copy, prefix, source.Namespaces.GetUriById(uri));
            }
        }
    }

    private void PreserveFragmentGaps(OfficeXmlTree source, int element, int copy) {
        var pending = new Stack<(int Source, int Copy)>();
        pending.Push((element, copy));
        while (pending.Count > 0) {
            (int from, int to) = pending.Pop();
            byte[]? tail = source.FragmentGap(from, leading: false);
            if (tail != null) (_fragmentTrailingMarkup ??= new Dictionary<int, byte[]>()).Add(to, tail);
            int originalChild = source.FirstChildOf(from);
            for (int child = FirstChildOf(to); child != NoNode; child = NextSiblingOf(child)) {
                byte[]? before = source.FragmentGap(originalChild, leading: true);
                if (before != null) (_fragmentLeadingMarkup ??= new Dictionary<int, byte[]>()).Add(child, before);
                if (KindOf(child) == OfficeXmlTreeNodeKind.Element) pending.Push((originalChild, child));
                originalChild = source.NextSiblingOf(originalChild);
            }
        }
    }

    /// <summary>Detaches an element while keeping the comments and instructions written before it.</summary>
    internal void RemoveKeepingLeadingMarkup(int node, bool keepEmptyElementMarkup = false) {
        byte[]? leading = FragmentGap(node, leading: true);
        if (keepEmptyElementMarkup) {
            // A removed element's comment may have moved to a trailing text node's leading gap.
            for (int child = FirstChildOf(node); child != NoNode; child = NextSiblingOf(child)) {
                leading = CollectMarkup(leading, FragmentGap(child, leading: true));
            }
            leading = CollectMarkup(leading, FragmentGap(node, leading: false));
        }
        int parent = ParentOf(node);
        int next = NextSiblingOf(node);
        Remove(node);
        if (leading == null || Array.IndexOf(leading, (byte)'<') < 0) return;

        if (next != NoNode) {
            byte[]? following = FragmentGap(next, leading: true);
            if (next < _sourceNodeCount) _spans[next].GapStart = -1;
            (_fragmentLeadingMarkup ??= new Dictionary<int, byte[]>())[next] = CombineGaps(leading, following);
        } else {
            byte[]? existing = null;
            _fragmentTrailingMarkup?.TryGetValue(parent, out existing);
            (_fragmentTrailingMarkup ??= new Dictionary<int, byte[]>())[parent] = CombineGaps(leading, existing);
        }
    }

    private static byte[]? CollectMarkup(byte[]? before, byte[]? gap) =>
        gap == null || Array.IndexOf(gap, (byte)'<') < 0 ? before : before == null ? gap : CombineGaps(before, gap);

    private static byte[] CombineGaps(byte[] before, byte[]? after) {
        if (after == null) return before;
        var combined = new byte[checked(before.Length + after.Length)];
        Buffer.BlockCopy(before, 0, combined, 0, before.Length);
        Buffer.BlockCopy(after, 0, combined, before.Length, after.Length);
        return combined;
    }

    private byte[]? FragmentGap(int node, bool leading) {
        Dictionary<int, byte[]>? stored = leading ? _fragmentLeadingMarkup : _fragmentTrailingMarkup;
        byte[]? bytes = null;
        stored?.TryGetValue(node, out bytes);
        if (_source == null || node >= _sourceNodeCount) return bytes;

        ref Span span = ref _spans[node];
        int start = leading ? span.GapStart : span.TrailingGapStart;
        int end = leading ? span.StartTagStart : span.EndTagStart;
        if (start < 0 || end <= start) return bytes;
        var gap = new byte[end - start];
        Buffer.BlockCopy(_source, start, gap, 0, gap.Length);
        return bytes == null ? gap : leading ? CombineGaps(gap, bytes) : CombineGaps(bytes, gap);
    }
}
