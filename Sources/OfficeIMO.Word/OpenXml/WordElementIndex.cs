using System.Globalization;
using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>Reads a part's nodes once each, and again from the start after an attribute edit to one already read.</summary>
internal struct WordElementFeed {
    private int _read;
    private int _edits;

    /// <summary>
    /// Moves to the end of the tree and returns the first node that was not read before. Zero means everything read
    /// earlier is out of date.
    /// </summary>
    internal int Advance(OfficeXmlTree tree) {
        int first = _edits == tree.SettledAttributeEdits ? _read : 0;
        _edits = tree.SettledAttributeEdits;
        _read = tree.SettleNodes();
        return first;
    }
}

/// <summary>
/// The elements of one part by a key their attributes hold, such as a relationship id. A lookup reads only the elements
/// added since the last one, so removing or adding items one at a time doesn't read the whole part for each.
/// </summary>
internal sealed class WordElementIndex {
    private readonly Dictionary<string, List<OfficeXmlNode>> _elements;
    private readonly Action<WordElementIndex, OfficeXmlNode> _read;
    private WordElementFeed _feed;

    /// <param name="read">Calls <see cref="Add"/> for the keys of an element.</param>
    /// <param name="comparer">Compares keys; ordinal by default.</param>
    internal WordElementIndex(Action<WordElementIndex, OfficeXmlNode> read, StringComparer? comparer = null) {
        _read = read;
        _elements = new Dictionary<string, List<OfficeXmlNode>>(comparer ?? StringComparer.Ordinal);
    }

    internal void Add(string key, OfficeXmlNode element) {
        if (!_elements.TryGetValue(key, out List<OfficeXmlNode>? elements)) _elements.Add(key, elements = new List<OfficeXmlNode>(1));
        elements.Add(element);
    }

    /// <summary>The elements of <paramref name="tree"/> with the key, in no particular order, without those that were removed.</summary>
    internal List<OfficeXmlNode> Find(OfficeXmlTree tree, string key) {
        lock (_elements) return Candidates(tree, key)?.FindAll(IsAttached) ?? new List<OfficeXmlNode>();
    }

    /// <summary>Whether <paramref name="tree"/> has an element with the key.</summary>
    internal bool Contains(OfficeXmlTree tree, string key) {
        lock (_elements) return Candidates(tree, key)?.Exists(IsAttached) == true;
    }

    private List<OfficeXmlNode>? Candidates(OfficeXmlTree tree, string key) {
        int first = _feed.Advance(tree);
        if (first == 0) _elements.Clear();
        for (int node = first; node < tree.NodeCount; node++) {
            if (tree.KindOf(node) == OfficeXmlTreeNodeKind.Element) _read(this, new OfficeXmlNode(tree, node));
        }
        return _elements.TryGetValue(key, out List<OfficeXmlNode>? elements) ? elements : null;
    }

    internal static bool IsAttached(OfficeXmlNode element) {
        if (element.Tree is not { } tree) return false;
        int node = element.Node;
        while (tree.ParentOf(node) is int parent && parent != OfficeXmlTree.NoNode) node = parent;
        return node == tree.Root;
    }

    private static readonly ConditionalWeakTable<OfficeXmlTree, WordElementIndex> RelationshipReferences = new();
    private static readonly ConditionalWeakTable<OfficeXmlTree, WordElementIndex> CommentMarkers = new();
    private static readonly ConditionalWeakTable<OfficeXmlTree, WordElementIndex> NumberReferences = new();

    /// <summary>The range starts, range ends and references of a comment in the part, in any compatibility branch.</summary>
    internal static List<OfficeXmlNode> MarkersOfComment(OfficeXmlTree tree, string id) =>
        CommentMarkers.GetValue(tree, _ => new WordElementIndex((index, element) => {
            if (element.NamespaceId == WordXml.W && element.LocalName is "commentRangeStart" or "commentRangeEnd" or "commentReference" &&
                element.WAttr("id") is { } key) index.Add(key, element);
        })).Find(tree, id);

    private static readonly ConditionalWeakTable<OfficeXmlTree, WordElementIndex> LinkedLevels = new();

    /// <summary>The <c>w:pStyle</c> elements of the numbering part: levels whose paragraph style takes its number from them.</summary>
    internal static List<OfficeXmlNode> LevelsLinkedToStyles(OfficeXmlTree tree) =>
        LinkedLevels.GetValue(tree, _ => new WordElementIndex((index, element) => {
            if (element.Is(WordXml.W, "pStyle")) index.Add(string.Empty, element);
        })).Find(tree, string.Empty);

    private static readonly ConditionalWeakTable<OfficeXmlTree, WordElementIndex> ControlKeys = new();

    /// <summary>
    /// Every element around a content control with the tag or alias, so a caller can tell which blocks to look in.
    /// </summary>
    /// <param name="tree">The part with the controls.</param>
    /// <param name="attribute"><c>tag</c> or <c>alias</c>.</param>
    /// <param name="value">The tag or alias to look for.</param>
    internal static HashSet<OfficeXmlNode> BlocksWithControl(OfficeXmlTree tree, string attribute, string value) {
        var blocks = new HashSet<OfficeXmlNode>();
        foreach (OfficeXmlNode found in ControlKeys.GetValue(tree, _ => new WordElementIndex((index, element) => {
            if ((element.Is(WordXml.W, "tag") || element.Is(WordXml.W, "alias")) && element.WVal() is { } key) index.Add(element.LocalName + ":" + key, element);
        })).Find(tree, attribute + ":" + value)) {
            for (OfficeXmlNode parent = found.Parent; parent.Exists && blocks.Add(parent); parent = parent.Parent) { }
        }
        return blocks;
    }

    /// <summary>The <c>w:numId</c> elements of the part that name a list.</summary>
    internal static List<OfficeXmlNode> ReferencesToList(OfficeXmlTree tree, int numberId) =>
        NumberReferences.GetValue(tree, _ => new WordElementIndex((index, element) => {
            if (element.Is(WordXml.W, "numId") && element.WInt32("val") is int key) index.Add(key.ToString(CultureInfo.InvariantCulture), element);
        })).Find(tree, numberId.ToString(CultureInfo.InvariantCulture));

    /// <summary>Whether an element of the part, in any compatibility branch, refers to the relationship.</summary>
    internal static bool ReferencesRelationship(OfficeXmlTree tree, string id) =>
        RelationshipReferences.GetValue(tree, _ => new WordElementIndex((index, element) => {
            OfficeXmlTree owner = element.Tree!;
            int count = owner.AttributeCountOf(element.Node);
            for (int position = 0; position < count; position++) {
                if (owner.AttributeNameAt(element.Node, position).NamespaceId == OfficeXmlNamespaces.Relationships)
                    index.Add(owner.AttributeValueAt(element.Node, position), element);
            }
        })).Contains(tree, id);
}

/// <summary>
/// The highest identifier among the children of a part's root, such as the notes of a notes part. It holds while the
/// child with that identifier stays; elements added since the last read are taken in as they come.
/// </summary>
internal sealed class WordHighestId {
    private static readonly ConditionalWeakTable<OfficeXmlTree, Dictionary<string, WordHighestId>> ByTree = new();
    private readonly string _name;
    private readonly string _attribute;
    private WordElementFeed _feed;
    private OfficeXmlNode _holder;
    private long _highest;

    private WordHighestId(string name, string attribute) {
        _name = name;
        _attribute = attribute;
    }

    /// <summary>The highest identifier of the children named <paramref name="name"/>, or null when there is none. One without a number counts as 0.</summary>
    internal static long? Read(OfficeXmlNode root, string name, string attribute = "id") {
        if (root.Tree is not { } tree) return null;
        Dictionary<string, WordHighestId> known = ByTree.GetValue(tree, _ => new Dictionary<string, WordHighestId>(StringComparer.Ordinal));
        lock (known) {
            if (!known.TryGetValue(name, out WordHighestId? highest)) known.Add(name, highest = new WordHighestId(name, attribute));
            return highest.Read(tree, root);
        }
    }

    private long? Read(OfficeXmlTree tree, OfficeXmlNode root) {
        int first = _feed.Advance(tree);
        if (first == 0 || _holder.Parent != root) {
            _holder = default;
            foreach (OfficeXmlNode child in root.WElements(_name)) Take(child);
        } else {
            for (int node = first; node < tree.NodeCount; node++) {
                if (tree.ParentOf(node) == root.Node && tree.IsElement(node, WordXml.W, _name)) Take(new OfficeXmlNode(tree, node));
            }
        }
        return _holder.IsNone ? null : _highest;
    }

    private void Take(OfficeXmlNode child) {
        long id = long.TryParse(child.WAttr(_attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out long parsed) ? parsed : 0;
        if (_holder.Exists && id <= _highest) return;
        _holder = child;
        _highest = id;
    }
}
