namespace OfficeIMO.Core.Internal.OpenXml;

internal sealed partial class OfficeXmlTree {
    private Dictionary<int, byte[]>? _fragmentLeadingMarkup;
    private Dictionary<int, byte[]>? _fragmentTrailingMarkup;

    /// <summary>Copies a parsed fragment into a tree that shares its namespaces, including its comments and instructions.</summary>
    internal int ImportFragment(OfficeXmlTree source, int element) {
        if (!ReferenceEquals(source.Namespaces, Namespaces)) throw new ArgumentException("The trees must share their namespace table.", nameof(source));
        int copy = ImportOrClone(source, element, source.Namespaces.GetName(source._nodes[element].Name));
        PreserveFragmentBindings(source, element, copy);
        PreserveFragmentGaps(source, element, copy);
        return copy;
    }

    /// <summary>Writes a standalone element with its comments, instructions and inherited compatibility prefixes.</summary>
    internal byte[] WriteFragment(int element) {
        OfficeXmlTree fragment = new(Namespaces, 32, 32);
        fragment.Root = fragment.ImportFragment(this, element);
        return fragment.WriteElement(fragment.Root);
    }

    /// <summary>Moves an element within the tree together with the comments and instructions before it.</summary>
    internal void MoveWithLeadingMarkup(int node, int destination, int before = NoNode) {
        byte[]? leading = FragmentGap(node, leading: true);
        Remove(node);
        InsertBefore(destination, node, before);
        if (leading != null) SetFragmentLeadingMarkup(node, leading);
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

    /// <summary>Removes a wrapper while retaining its children and all source markup between them.</summary>
    internal void UnwrapElement(int element) {
        int parent = ParentOf(element);
        int nextSibling = NextSiblingOf(element);
        byte[]? pending = FragmentGap(element, leading: true);
        for (int child = FirstChildOf(element); child != NoNode;) {
            int next = NextSiblingOf(child);
            byte[]? leading = JoinFragmentGaps(pending, FragmentGap(child, leading: true));
            Remove(child);
            InsertBefore(parent, child, element);
            if (leading != null) SetFragmentLeadingMarkup(child, leading);
            pending = null;
            child = next;
        }
        pending = JoinFragmentGaps(pending, FragmentGap(element, leading: false));
        Remove(element);
        if (pending == null) return;

        if (nextSibling != NoNode) {
            SetFragmentLeadingMarkup(nextSibling, JoinFragmentGaps(pending, FragmentGap(nextSibling, leading: true))!);
        } else {
            var trailing = _fragmentTrailingMarkup ??= new Dictionary<int, byte[]>();
            trailing.TryGetValue(parent, out byte[]? existing);
            trailing[parent] = JoinFragmentGaps(pending, existing)!;
        }
    }

    private void SetFragmentLeadingMarkup(int node, byte[] markup) {
        if (node < _sourceNodeCount) _spans[node].GapStart = -1;
        (_fragmentLeadingMarkup ??= new Dictionary<int, byte[]>())[node] = markup;
    }

    private static byte[]? JoinFragmentGaps(byte[]? first, byte[]? second) {
        if (first == null) return second;
        if (second == null) return first;
        var result = new byte[checked(first.Length + second.Length)];
        Buffer.BlockCopy(first, 0, result, 0, first.Length);
        Buffer.BlockCopy(second, 0, result, first.Length, second.Length);
        return result;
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
