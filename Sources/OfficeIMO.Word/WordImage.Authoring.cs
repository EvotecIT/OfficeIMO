using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

[PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
public partial class WordImage {
    /// <summary>Gets the paragraph containing this image occurrence.</summary>
    public WordParagraph Paragraph {
        get {
            OfficeXmlNode paragraph = OccurrenceNode.AncestorOrSelf(WordXml.W, "p");
            if (paragraph.IsNone) throw new InvalidOperationException("The image is not attached to a paragraph.");
            return WordParagraph.Wrap(_document, paragraph, OccurrenceNode.AncestorOrSelf(WordXml.W, "r"));
        }
    }

    /// <summary>Gets or sets the external hyperlink wrapping this image. Null removes the link.</summary>
    public Uri? Hyperlink {
        get {
            OfficeXmlNode link = OccurrenceNode.AncestorOrSelf(WordXml.W, "hyperlink");
            return link.IsNone ? null : new WordHyperlink(_document, Paragraph.ParagraphNode, link).Uri;
        }
        set {
            OfficeXmlNode run = OccurrenceNode.AncestorOrSelf(WordXml.W, "r");
            if (run.IsNone) throw new InvalidOperationException("The image is not attached to a run.");
            OfficeXmlNode paragraph = Paragraph.ParagraphNode;
            OfficeXmlNode parent = run.Parent;
            if (parent.Is(WordXml.W, "hyperlink")) {
                if (value != null) {
                    new WordHyperlink(_document, paragraph, parent).Uri = value;
                } else {
                    foreach (OfficeXmlNode content in parent.Elements().ToList()) {
                        content.Remove();
                        parent.Parent.InsertBefore(content, parent);
                    }
                    parent.Remove();
                    MarkImageChanged();
                }
                return;
            }
            if (value == null) return;
            WordPartView owner = WordPackageView.PartContaining(_document, paragraph)
                ?? throw new InvalidOperationException("The image's relationship owner is missing.");
            run = IsolateImageRun(run);
            OfficeXmlNode hyperlink = run.Parent.CreateElement(WordXml.W, "hyperlink");
            hyperlink.SetAttribute(WordXml.R, "id", owner.AddHyperlinkRelationship(value.OriginalString, isExternal: true));
            hyperlink = run.Parent.InsertBefore(hyperlink, run);
            run.Remove();
            hyperlink.Append(run);
            MarkImageChanged();
        }
    }

    /// <summary>
    /// Links a picture that has no link yet to an address or to a bookmark in the document. The link is also written on the
    /// drawing, where Word keeps the links of pictures.
    /// </summary>
    internal void SetLink(Uri? uri, string? bookmarkName) {
        WordParagraph paragraph = Paragraph;
        OfficeXmlNode run = IsolateImageRun(OccurrenceNode.AncestorOrSelf(WordXml.W, "r"));
        if (uri != null) WordHyperlink.AddHyperlinkContent(paragraph, new[] { run }, uri, moveContent: true);
        else WordHyperlink.AddHyperlinkContent(paragraph, new[] { run }, bookmarkName!, moveContent: true);
        OfficeXmlNode properties = EditFrameProperties();
        if (!properties.IsNone) {
            string? relationshipId = run.Parent.Attribute(WordXml.R, "id");
            if (relationshipId == null) {
                WordPartView owner = WordPackageView.PartContaining(_document, paragraph.ParagraphNode)
                    ?? throw new InvalidOperationException("The image's relationship owner is missing.");
                relationshipId = owner.AddHyperlinkRelationship("#" + bookmarkName, isExternal: false);
            }
            OfficeXmlNode link = properties.CreateElement(WordXml.A, "hlinkClick");
            link.SetAttribute(WordXml.R, "id", relationshipId);
            OfficeXmlNode first = properties.FirstChild;
            if (first.IsNone) properties.Append(link); else properties.InsertBefore(link, first);
        }
        MarkImageChanged();
    }

    /// <summary>Gets or sets the screen tip of the hyperlink wrapping this image.</summary>
    /// <remarks>
    /// Set <see cref="Hyperlink"/> first. Null or an empty string removes the screen tip; setting text on an image without a
    /// hyperlink throws <see cref="InvalidOperationException"/>.
    /// </remarks>
    public string? HyperlinkTooltip {
        get {
            OfficeXmlNode link = OccurrenceNode.AncestorOrSelf(WordXml.W, "hyperlink");
            return link.IsNone ? null : link.Attribute(WordXml.W, "tooltip");
        }
        set {
            OfficeXmlNode link = OccurrenceNode.AncestorOrSelf(WordXml.W, "hyperlink");
            if (link.IsNone) {
                if (string.IsNullOrEmpty(value)) return;
                throw new InvalidOperationException("The image has no hyperlink to describe.");
            }
            link.SetAttribute(WordXml.W, "tooltip", string.IsNullOrEmpty(value) ? null : value);
            MarkImageChanged();
        }
    }

    private OfficeXmlNode IsolateImageRun(OfficeXmlNode run) {
        OfficeXmlNode content = OccurrenceNode;
        while (content.Parent != run) {
            content = content.Parent;
            if (content.IsNone) throw new InvalidOperationException("The image is not contained in its run.");
        }
        OfficeXmlNode[] siblings = run.Elements().Where(element => !element.Is(WordXml.W, "rPr") && element.LocalName != "extLst").ToArray();
        if (siblings.Length == 1) return run;
        OfficeXmlNode properties = run.WChild("rPr");
        OfficeXmlNode isolated = NewRun();
        OfficeXmlNode suffix = default;
        foreach (OfficeXmlNode following in siblings.SkipWhile(element => element != content).Skip(1)) {
            if (suffix.IsNone) suffix = run.InsertAfterSelf(NewRun());
            following.Remove();
            suffix.Append(following);
        }
        isolated = run.InsertAfterSelf(isolated);
        content.Remove();
        isolated.Append(content);
        return isolated;

        OfficeXmlNode NewRun() {
            OfficeXmlNode newRun = run.CreateElement(WordXml.W, "r");
            if (!properties.IsNone) newRun.Append(properties.Clone());
            return newRun;
        }
    }

    /// <summary>Clamps the displayed width while retaining the image's other authoring properties.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal WordImage SetMaxWidth(OfficeLength width) {
        if (width <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(width));
        if (Width is not OfficeLength current || current > width) Width = width;
        return this;
    }
}
