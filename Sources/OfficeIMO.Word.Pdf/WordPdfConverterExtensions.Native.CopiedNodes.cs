namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private static readonly AsyncLocal<NativeCopiedNodes?> CurrentNativeCopiedNodes = new();

    /// <summary>
    /// The paragraph or run of the document that <paramref name="Node"/> stands for, and whether the copy that is drawn for it holds
    /// its first and its last word.
    /// </summary>
    private readonly record struct NativeNodeSource(OfficeXmlNode Node, bool HoldsStart, bool HoldsEnd);

    /// <summary>
    /// The paragraphs and runs that are drawn as copies: the parts of a paragraph that page and column breaks split, and the paragraphs
    /// of a frame. What the export knows about a node of the document is found through its source.
    /// </summary>
    private sealed class NativeCopiedNodes : IDisposable {
        private readonly NativeCopiedNodes? _previous = CurrentNativeCopiedNodes.Value;
        private readonly Dictionary<OfficeXmlNode, NativeNodeSource> _sources = new();

        internal NativeCopiedNodes() => CurrentNativeCopiedNodes.Value = this;

        internal bool TryGet(OfficeXmlNode copy, out NativeNodeSource source) {
            for (NativeCopiedNodes? copies = this; copies != null; copies = copies._previous)
                if (copies._sources.TryGetValue(copy, out source)) return true;
            source = default;
            return false;
        }

        /// <summary>Records a copy that holds the start or the end of its source. The source can be such a copy itself.</summary>
        internal void Add(OfficeXmlNode source, OfficeXmlNode copy, bool holdsStart = true, bool holdsEnd = true) {
            NativeNodeSource known = TryGet(source, out NativeNodeSource found) ? found : new NativeNodeSource(source, true, true);
            _sources[copy] = known with { HoldsStart = known.HoldsStart && holdsStart, HoldsEnd = known.HoldsEnd && holdsEnd };
        }

        /// <summary>Records the paragraphs and runs of a whole copy, the copied node included.</summary>
        internal void AddAll(OfficeXmlNode source, OfficeXmlNode copy) {
            if (IsCounted(source)) Add(source, copy);
            using IEnumerator<OfficeXmlNode> copies = copy.DescendantElements().Where(IsCounted).GetEnumerator();
            foreach (OfficeXmlNode node in source.DescendantElements().Where(IsCounted))
                if (copies.MoveNext()) Add(node, copies.Current);

            static bool IsCounted(OfficeXmlNode node) => node.IsW("r") || node.IsW("p");
        }

        public void Dispose() => CurrentNativeCopiedNodes.Value = _previous;
    }

    /// <summary>Copies a node with all it holds, for content that is drawn as a copy.</summary>
    private static OfficeXmlNode CloneNativeNode(OfficeXmlNode source) {
        OfficeXmlNode copy = source.Clone();
        CurrentNativeCopiedNodes.Value?.AddAll(source, copy);
        return copy;
    }

    /// <summary>What a paragraph or run stands for: its source when it is a copy, and otherwise itself.</summary>
    private static NativeNodeSource GetNativeNodeSource(OfficeXmlNode node) =>
        CurrentNativeCopiedNodes.Value is { } copies && copies.TryGet(node, out NativeNodeSource source) ? source : new NativeNodeSource(node, true, true);

    /// <summary>The paragraph of the document that a copy is drawn for, so what its section sets, such as the line grid, still applies.</summary>
    private static WordParagraph GetNativeSourceParagraph(WordParagraph paragraph) =>
        paragraph.Node() is { Exists: true } node && GetNativeNodeSource(node).Node is var source && source != node
            ? WordConverterNodes.ParagraphView(paragraph._document, source) : paragraph;
}
