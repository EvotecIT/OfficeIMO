namespace OfficeIMO.OpenDocument;

/// <summary>Kind of node in an ODT paragraph's ordered inline syntax.</summary>
public enum OdtInlineNodeKind {
    /// <summary>Plain text, including ODF space, tab, and line-break elements.</summary>
    Text,
    /// <summary>A styled text span.</summary>
    Span,
    /// <summary>A hyperlink.</summary>
    Hyperlink,
    /// <summary>An embedded image frame.</summary>
    Image,
    /// <summary>A collapsed bookmark marker.</summary>
    Bookmark,
    /// <summary>A bookmark range start marker.</summary>
    BookmarkStart,
    /// <summary>A bookmark range end marker.</summary>
    BookmarkEnd,
    /// <summary>An inline element not represented by the current typed surface.</summary>
    Other,
    /// <summary>A native footnote or endnote reference and body.</summary>
    Note,
    /// <summary>A native page, count, date, or time field.</summary>
    Field
}

/// <summary>
/// An ordered typed view of ODT inline syntax. Spans and hyperlinks retain their
/// child nodes in document order so nested formatting can be resolved by consumers.
/// </summary>
public sealed class OdtInlineNode {
    private string? _text;
    private readonly string? _textContribution;

    private OdtInlineNode(OdtInlineNodeKind kind, string? text, OdtSpan? span = null,
        OdtHyperlink? hyperlink = null, OdtImage? image = null, OdtField? field = null, OdtNote? note = null, string? name = null,
        string? qualifiedName = null, IReadOnlyList<OdtInlineNode>? children = null,
        string? textContribution = null, XElement? element = null) {
        Kind = kind;
        _text = text;
        _textContribution = textContribution;
        Span = span;
        Hyperlink = hyperlink;
        Image = image;
        Field = field;
        Note = note;
        Name = name;
        QualifiedName = qualifiedName;
        Element = element;
        Children = children ?? Array.Empty<OdtInlineNode>();
    }

    /// <summary>Node kind.</summary>
    public OdtInlineNodeKind Kind { get; }
    /// <summary>Decoded text contributed by this node.</summary>
    public string Text {
        get {
            if (_text != null) return _text;
            var builder = new StringBuilder();
            AppendSnapshotText(Children, builder);
            return _text = builder.ToString();
        }
    }
    /// <summary>Styled span for <see cref="OdtInlineNodeKind.Span"/>.</summary>
    public OdtSpan? Span { get; }
    /// <summary>Hyperlink for <see cref="OdtInlineNodeKind.Hyperlink"/>.</summary>
    public OdtHyperlink? Hyperlink { get; }
    /// <summary>Image for <see cref="OdtInlineNodeKind.Image"/>.</summary>
    public OdtImage? Image { get; }
    /// <summary>Native field for <see cref="OdtInlineNodeKind.Field"/>.</summary>
    public OdtField? Field { get; }
    /// <summary>Native note for <see cref="OdtInlineNodeKind.Note"/>.</summary>
    public OdtNote? Note { get; }
    /// <summary>Bookmark name for bookmark marker nodes.</summary>
    public string? Name { get; }
    /// <summary>Expanded XML name for an unrepresented element.</summary>
    public string? QualifiedName { get; }
    /// <summary>The unrepresented element itself.</summary>
    internal XElement? Element { get; }
    /// <summary>Ordered content inside a span or hyperlink; empty for leaf nodes.</summary>
    public IReadOnlyList<OdtInlineNode> Children { get; }

    internal static IReadOnlyList<OdtInlineNode> Read(
        OdtDocument document,
        XElement paragraph,
        string partPath, Func<XElement>? materializeForEdit = null) {
        int remainingCharacters = OdfTextCodec.MaximumDecodedCharacters;
        return ReadChildren(document, paragraph, partPath, materializeForEdit, OdfTextCodec.Snapshot(paragraph), ref remainingCharacters);
    }

    private static IReadOnlyList<OdtInlineNode> ReadChildren(
        OdtDocument document, XElement parent, string partPath, Func<XElement>? materializeForEdit,
        OdfTextCodec.TextSnapshot decoded, ref int remainingCharacters) {
        var result = new List<OdtInlineNode>();
        var plainNodes = new List<XNode>();

        void FlushPlain(ref int remaining) {
            if (plainNodes.Count == 0) return;
            string text = decoded.ReadNodes(plainNodes, ref remaining);
            if (text.Length > 0) result.Add(new OdtInlineNode(OdtInlineNodeKind.Text, text));
            plainNodes.Clear();
        }

        foreach (XNode node in parent.Nodes()) {
            if (node is XText) {
                plainNodes.Add(node);
                continue;
            }
            if (!(node is XElement element)) continue;
            if (element.Name == OdfNamespaces.Text + "s"
                || element.Name == OdfNamespaces.Text + "tab"
                || element.Name == OdfNamespaces.Text + "line-break") {
                plainNodes.Add(element);
                continue;
            }

            FlushPlain(ref remainingCharacters);
            Func<XElement>? childEdit = OdfElementMutation.ForDescendant(parent, element, materializeForEdit);
            if (element.Name == OdfNamespaces.Text + "span") {
                var span = new OdtSpan(document, element, partPath, childEdit);
                result.Add(new OdtInlineNode(OdtInlineNodeKind.Span, null, span: span,
                    children: ReadChildren(document, element, partPath, childEdit, decoded, ref remainingCharacters)));
            } else if (element.Name == OdfNamespaces.Text + "a") {
                var hyperlink = new OdtHyperlink(document, element, partPath, childEdit);
                result.Add(new OdtInlineNode(OdtInlineNodeKind.Hyperlink, null, hyperlink: hyperlink,
                    children: ReadChildren(document, element, partPath, childEdit, decoded, ref remainingCharacters)));
            } else if (element.Name == OdfNamespaces.Draw + "frame"
                && element.Element(OdfNamespaces.Draw + "image") != null) {
                var image = new OdtImage(document, element, partPath, childEdit);
                result.Add(new OdtInlineNode(OdtInlineNodeKind.Image, string.Empty, image: image,
                    textContribution: string.Empty));
            } else if (element.Name == OdfNamespaces.Text + "bookmark") {
                result.Add(BookmarkNode(OdtInlineNodeKind.Bookmark, element));
            } else if (element.Name == OdfNamespaces.Text + "bookmark-start") {
                result.Add(BookmarkNode(OdtInlineNodeKind.BookmarkStart, element));
            } else if (element.Name == OdfNamespaces.Text + "bookmark-end") {
                result.Add(BookmarkNode(OdtInlineNodeKind.BookmarkEnd, element));
            } else if (OdtField.TryGetKind(element.Name, out _)) {
                result.Add(new OdtInlineNode(OdtInlineNodeKind.Field, decoded.Read(element, ref remainingCharacters),
                    field: new OdtField(document, element, partPath, childEdit)));
            } else if (element.Name == OdfNamespaces.Text + "note") {
                result.Add(new OdtInlineNode(OdtInlineNodeKind.Note, string.Empty,
                    note: new OdtNote(document, element, partPath)));
            } else {
                result.Add(new OdtInlineNode(OdtInlineNodeKind.Other, decoded.Read(element, ref remainingCharacters),
                    qualifiedName: element.Name.ToString(), element: element));
            }
        }
        FlushPlain(ref remainingCharacters);
        return result;
    }

    private static OdtInlineNode BookmarkNode(OdtInlineNodeKind kind, XElement element) =>
        new OdtInlineNode(kind, string.Empty,
            name: (string?)element.Attribute(OdfNamespaces.Text + "name"));

    private static void AppendSnapshotText(IReadOnlyList<OdtInlineNode> children, StringBuilder builder) {
        foreach (OdtInlineNode child in children) {
            if (child.Kind == OdtInlineNodeKind.Span || child.Kind == OdtInlineNodeKind.Hyperlink) {
                AppendSnapshotText(child.Children, builder);
            } else {
                builder.Append(child._textContribution ?? child._text);
            }
        }
    }

}
