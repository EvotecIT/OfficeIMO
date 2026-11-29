using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>The drawing or VML element with a given identity in a paragraph.</summary>
internal struct WordDrawingOccurrence {
    private static readonly ConditionalWeakTable<OfficeXmlTree, Dictionary<int, string?>> VmlIdentityEdits = new();
    private readonly WordParagraph? _paragraph;
    private readonly int _namespace;
    private readonly string? _name;
    private readonly string? _identity;
    private OfficeXmlNode _paragraphNode;
    private OfficeXmlNode _node;

    internal WordDrawingOccurrence(WordParagraph? paragraph, OfficeXmlNode node) {
        _paragraph = paragraph;
        _node = paragraph?._document?.TrackRetainedNode(node) ?? node;
        _paragraphNode = node.Tree == null ? default : paragraph?.ParagraphNode ?? default;
        _namespace = node.NamespaceId;
        _name = node.LocalName;
        _identity = ReadIdentity(node);
    }

    internal OfficeXmlNode Node {
        get {
            if (_paragraph?._document is { } document && _node.Tree != null) {
                OfficeXmlNode live = document.ReadRetainedNode(_node);
                if (live.IsSdk || live.IsNone) {
                    _node = live;
                    return live;
                }
            }
            OfficeXmlTree? source = _node.Tree;
            if (source == null || _paragraphNode.IsNone || _paragraph == null) return _node;
            OfficeXmlNode paragraph = _paragraph.ParagraphNode;
            if (paragraph == _paragraphNode) return _node;

            int namespaceId = _namespace;
            string? name = _name;
            string? identity = VmlIdentityEdits.TryGetValue(source, out var edits)
                && edits.TryGetValue(_node.Node, out string? changed) ? changed : _identity;
            OfficeXmlNode current = identity == null ? default : WordStoryContent.Descendants(paragraph)
                .SingleOrDefault(candidate => candidate.NamespaceId == namespaceId && candidate.LocalName == name &&
                    ReadIdentity(candidate) == identity);
            if (current.IsNone) throw new InvalidOperationException("Drawing is no longer present in the paragraph.");
            _node = current;
            _paragraphNode = paragraph;
            return current;
        }
    }

    internal static void RecordVmlIdentity(OfficeXmlNode node) {
        if (node.Tree is { } tree) VmlIdentityEdits.GetOrCreateValue(tree)[node.Node] = node.Attribute("id");
    }

    internal static OfficeXmlNode FrameOf(OfficeXmlNode drawing) {
        OfficeXmlNode inline = drawing.Child(WordXml.Wp, "inline");
        return inline.IsNone ? drawing.Child(WordXml.Wp, "anchor") : inline;
    }

    private static string? ReadIdentity(OfficeXmlNode node) => node.IsW("drawing")
        ? FrameOf(node).Child(WordXml.Wp, "docPr").Attribute("id")
        : node.Attribute("id");
}
