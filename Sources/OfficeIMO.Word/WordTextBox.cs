using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Represents a DrawingML or VML text box and its contents.</summary>
[PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
public sealed partial class WordTextBox : WordElement {
    private readonly WordDocument _document;
    private readonly WordParagraph _paragraph;
    private readonly OfficeXmlNode _occurrence;
    private OfficeXmlNode Occurrence => _document.ReadRetainedNode(_occurrence);

    /// <summary>Adds a text box in a new paragraph in the body.</summary>
    public WordTextBox(WordDocument wordDocument, string text, WordImageTextWrapping wrapTextImage)
        : this(wordDocument, wordDocument.AddParagraph(), text, wrapTextImage) { }

    /// <summary>Adds a text box in a header or footer.</summary>
    public WordTextBox(WordDocument wordDocument, WordHeaderFooter wordHeaderFooter, string text, WordImageTextWrapping wrapTextImage)
        : this(wordDocument, wordHeaderFooter.AddParagraph(newRun: true), text, wrapTextImage) { }

    /// <summary>Adds a text box in an existing paragraph.</summary>
    public WordTextBox(WordDocument wordDocument, WordParagraph paragraph, string text, WordImageTextWrapping wrapTextImage) {
        _document = wordDocument;
        _paragraph = paragraph;
        _occurrence = _document.TrackRetainedNode(CreateTextBox(paragraph, text, wrapTextImage));
    }

    internal WordTextBox(WordParagraph paragraph, OfficeXmlNode occurrence) {
        _document = paragraph._document;
        _paragraph = paragraph;
        _occurrence = _document.TrackRetainedNode(occurrence);
    }

    internal WordDocument Document => _document;
    internal OfficeXmlNode DrawingNode {
        get {
            OfficeXmlNode occurrence = Occurrence;
            if (occurrence.Is(WordXml.W, "drawing")) return occurrence;
            return occurrence.Is(WordXml.Mc, "AlternateContent")
                ? WordAlternateContentResolver.SelectBranch(occurrence).WChild("drawing") : default;
        }
    }
    internal OfficeXmlNode AnchorNode => DrawingNode.Child(WordXml.Wp, "anchor");
    internal OfficeXmlNode InlineNode => DrawingNode.Child(WordXml.Wp, "inline");
    internal OfficeXmlNode VmlShapeNode => VmlTextBoxNode.AncestorOrSelf(WordXml.V, "shape");
    internal OfficeXmlNode VmlTextBoxNode {
        get {
            OfficeXmlNode occurrence = Occurrence;
            return occurrence.Is(WordXml.V, "textbox") ? occurrence : default;
        }
    }
    private OfficeXmlNode Frame => AnchorNode.IsNone ? InlineNode : AnchorNode;
    private OfficeXmlNode GraphicData => Frame.Child(WordXml.A, "graphic").Child(WordXml.A, "graphicData");
    private OfficeXmlNode Shape {
        get {
            OfficeXmlNode direct = GraphicData.Elements(WordXml.Wps, "wsp").FirstOrDefault();
            return direct.IsNone ? WordFieldInventory.EnumerateFieldContent(GraphicData).FirstOrDefault(
                node => node.Is(WordXml.Wps, "wsp") && !node.Elements(WordXml.Wps, "txbx").FirstOrDefault().IsNone) : direct;
        }
    }

    internal OfficeXmlNode ShapePropertiesNode => Shape.Elements(WordXml.Wps, "spPr").FirstOrDefault();
    internal OfficeXmlNode BodyPropertiesNode => Shape.Elements(WordXml.Wps, "bodyPr").FirstOrDefault();
    internal OfficeXmlNode BoxContentNode {
        get {
            OfficeXmlNode textbox = Shape.Elements(WordXml.Wps, "txbx").FirstOrDefault();
            return textbox.IsNone ? WordFieldInventory.EnumerateFieldContent(VmlTextBoxNode).FirstOrDefault(
                child => child.Is(WordXml.W, "txbxContent")) : textbox.WChild("txbxContent");
        }
    }

    /// <summary>Gets the editable paragraphs and runs inside the text box.</summary>
    public IReadOnlyList<WordParagraph> Paragraphs {
        get {
            var paragraphs = new List<WordParagraph>();
            foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(BoxContentNode)) {
                if (!node.Is(WordXml.W, "r")) continue;
                OfficeXmlNode parent = node.AncestorOrSelf(WordXml.W, "p");
                if (!parent.IsNone) paragraphs.Add(WordParagraph.Wrap(_document, parent, node));
            }
            return paragraphs;
        }
    }

    /// <summary>Gets the text box's direct body elements in document order.</summary>
    public IReadOnlyList<WordElement> Elements => WordDocumentTraversal.ProjectStoryElements(_document, BoxContentNode);

    /// <summary>Gets or sets the accessibility description for the text box.</summary>
    public string? Description {
        get => Frame.Child(WordXml.Wp, "docPr").Attribute("descr") ?? VmlShapeNode.Attribute("alt");
        set {
            OfficeXmlNode properties = Frame.Child(WordXml.Wp, "docPr");
            if (!properties.IsNone) properties.SetAttribute("descr", value);
            if (!VmlShapeNode.IsNone) VmlShapeNode.SetAttribute("alt", value);
            MarkChanged();
        }
    }

    /// <summary>Gets or sets the horizontal position reference point.</summary>
    public WordHorizontalRelativePosition? HorizontalPositionRelativeFrom {
        get {
            string? token = Position(horizontal: true).Attribute("relativeFrom");
            return token == null ? null : WordDrawingPosition.Parse<WordHorizontalRelativePosition>(token);
        }
        set {
            OfficeXmlNode position = Position(horizontal: true);
            if (value.HasValue && !position.IsNone) position.SetAttribute("relativeFrom", WordDrawingPosition.Token(value.Value));
            MarkChanged();
        }
    }

    /// <summary>Gets or sets the text wrapping mode for the box.</summary>
    public WordImageTextWrapping? WrapText {
        get => WordWrapTextImage.Read(DrawingNode);
        set {
            if (!value.HasValue) throw new ArgumentNullException(nameof(value));
            WordWrapTextImage.Write(DrawingNode, value, nullAllowedOnInline: false);
            MarkChanged();
        }
    }

    /// <summary>Gets or sets the horizontal alignment for anchored boxes.</summary>
    public WordTextBoxHorizontalAlignment HorizontalAlignment {
        get {
            OfficeXmlNode alignment = Position(horizontal: true).Child(WordXml.Wp, "align");
            return alignment.IsNone ? WordTextBoxHorizontalAlignment.Center : WordTextBoxHorizontalAlignmentSerializer.FromString(alignment.InnerText);
        }
        set {
            OfficeXmlNode position = EditPosition(horizontal: true);
            if (position.IsNone) return;
            position.RemoveChildren(WordXml.Wp, "posOffset");
            UpdatePositionText(position, "align", WordTextBoxHorizontalAlignmentSerializer.ToString(value));
            MarkChanged();
        }
    }

    /// <summary>Gets or sets the vertical position reference point.</summary>
    public WordVerticalRelativePosition VerticalPositionRelativeFrom {
        get {
            string? token = Position(horizontal: false).Attribute("relativeFrom");
            return token == null ? WordVerticalRelativePosition.Page : WordDrawingPosition.Parse<WordVerticalRelativePosition>(token);
        }
        set {
            OfficeXmlNode position = Position(horizontal: false);
            if (!position.IsNone) position.SetAttribute("relativeFrom", WordDrawingPosition.Token(value));
            MarkChanged();
        }
    }

    /// <summary>Gets or sets a vertical offset in physical units.</summary>
    public OfficeLength? VerticalPositionOffset {
        get => ReadOffset(horizontal: false);
        set => WriteOffset(value, horizontal: false);
    }

    /// <summary>Gets or sets a horizontal offset in physical units.</summary>
    public OfficeLength? HorizontalPositionOffset {
        get => ReadOffset(horizontal: true);
        set => WriteOffset(value, horizontal: true);
    }

    private OfficeXmlNode Position(bool horizontal) => AnchorNode.Child(WordXml.Wp, horizontal ? "positionH" : "positionV");

    private OfficeLength? ReadOffset(bool horizontal) => long.TryParse(Position(horizontal).Child(WordXml.Wp, "posOffset").InnerText,
        NumberStyles.Integer, CultureInfo.InvariantCulture, out long emus) ? OfficeLength.Emus(emus) : null;

    private void WriteOffset(OfficeLength? value, bool horizontal) {
        if (!value.HasValue) return;
        int emus = checked((int)value.Value.ToEmus());
        OfficeXmlNode position = EditPosition(horizontal);
        if (position.IsNone) return;
        position.RemoveChildren(WordXml.Wp, "align");
        UpdatePositionText(position, "posOffset", emus.ToString(CultureInfo.InvariantCulture));
        MarkChanged();
    }

    private OfficeXmlNode EditPosition(bool horizontal) {
        OfficeXmlNode anchor = AnchorNode;
        OfficeXmlNode position = Position(horizontal);
        if (!position.IsNone || anchor.IsNone) return position;
        OfficeXmlNode reference = horizontal ? Position(horizontal: false) : default;
        if (reference.IsNone) reference = anchor.Child(WordXml.Wp, "extent");
        OfficeXmlNode newPosition = anchor.CreateElement(WordXml.Wp, horizontal ? "positionH" : "positionV");
        position = reference.IsNone ? WordParagraph.InsertBeforeTerminalExtension(anchor, newPosition) : anchor.InsertBefore(newPosition, reference);
        position.SetAttribute("relativeFrom", "page");
        return position;
    }

    private static void UpdatePositionText(OfficeXmlNode position, string name, string value) {
        OfficeXmlNode child = position.Child(WordXml.Wp, name);
        if (child.IsNone) child = AppendBoxChild(position, WordXml.Wp, name);
        child.SetInnerText(value);
    }

    /// <summary>Gets or sets the relative width percentage.</summary>
    public int? RelativeWidthPercentage {
        get => ReadRelativeSize(horizontal: true);
        set => WriteRelativeSize(value, horizontal: true);
    }

    /// <summary>Gets or sets the relative height percentage.</summary>
    public int? RelativeHeightPercentage {
        get => ReadRelativeSize(horizontal: false);
        set => WriteRelativeSize(value, horizontal: false);
    }

    private OfficeXmlNode RelativeSize(bool horizontal) => AnchorNode.Elements(WordXml.Wp14, horizontal ? "sizeRelH" : "sizeRelV").FirstOrDefault();

    private int? ReadRelativeSize(bool horizontal) {
        OfficeXmlNode size = RelativeSize(horizontal);
        OfficeXmlNode percentage = size.Elements(WordXml.Wp14, horizontal ? "pctWidth" : "pctHeight").FirstOrDefault();
        return percentage.IsNone ? null : int.Parse(percentage.InnerText, CultureInfo.CurrentCulture) / 1000;
    }

    private void WriteRelativeSize(int? value, bool horizontal) {
        if (!value.HasValue || AnchorNode.IsNone) return;
        OfficeXmlNode size = EditRelativeSize(horizontal);
        OfficeXmlNode percentage = EditPercentage(size, horizontal);
        percentage.SetInnerText((value.Value * 1000).ToString(CultureInfo.CurrentCulture));
        MarkChanged();
    }

    private OfficeXmlNode EditRelativeSize(bool horizontal) {
        OfficeXmlNode size = RelativeSize(horizontal);
        if (!size.IsNone) return size;
        OfficeXmlNode anchor = AnchorNode;
        return WordParagraph.InsertBeforeTerminalExtension(anchor, anchor.CreateElement(WordXml.Wp14, horizontal ? "sizeRelH" : "sizeRelV", "wp14"));
    }

    private static OfficeXmlNode EditPercentage(OfficeXmlNode parent, bool horizontal) {
        string name = horizontal ? "pctWidth" : "pctHeight";
        OfficeXmlNode child = parent.Elements(WordXml.Wp14, name).FirstOrDefault();
        return child.IsNone ? WordParagraph.InsertBeforeTerminalExtension(parent, parent.CreateElement(WordXml.Wp14, name, "wp14")) : child;
    }

    /// <summary>Gets or sets how the box automatically fits its text.</summary>
    public WordTextBoxAutoFitType AutoFit {
        get {
            OfficeXmlNode body = EditBodyProperties();
            if (!body.Child(WordXml.A, "spAutoFit").IsNone) return WordTextBoxAutoFitType.ResizeShapeToFitText;
            if (!body.Child(WordXml.A, "normAutofit").IsNone) return WordTextBoxAutoFitType.ShrinkTextOnOverflow;
            return WordTextBoxAutoFitType.NoAutoFit;
        }
        set {
            OfficeXmlNode body = EditBodyProperties();
            foreach (string name in new[] { "spAutoFit", "normAutofit", "noAutofit" }) body.RemoveChildren(WordXml.A, name);
            AppendBoxChild(body, WordXml.A, value switch {
                WordTextBoxAutoFitType.ResizeShapeToFitText => "spAutoFit",
                WordTextBoxAutoFitType.ShrinkTextOnOverflow => "normAutofit",
                _ => "noAutofit"
            });
            MarkChanged();
        }
    }

    private OfficeXmlNode EditBodyProperties() {
        OfficeXmlNode shape = Shape;
        if (shape.IsNone) throw new InvalidOperationException("Text box shape is not available.");
        OfficeXmlNode properties = BodyPropertiesNode;
        if (!properties.IsNone) return properties;
        MarkChanged();
        return AppendBoxShapeChild(shape, "bodyPr");
    }

    /// <summary>Gets or sets whether the box resizes to fit its text.</summary>
    public bool AutoFitToTextSize {
        get => AutoFit == WordTextBoxAutoFitType.ResizeShapeToFitText;
        set => AutoFit = value ? WordTextBoxAutoFitType.ResizeShapeToFitText : WordTextBoxAutoFitType.NoAutoFit;
    }

    /// <summary>Gets or sets the horizontal reference used by relative sizing.</summary>
    public WordTextBoxHorizontalSizeReference? SizeRelativeHorizontally {
        get {
            string? token = RelativeSize(horizontal: true).Attribute("relativeFrom");
            return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(
                token, out WordTextBoxHorizontalSizeReference value), value, token);
        }
        set {
            if (AnchorNode.IsNone) return;
            if (!value.HasValue) {
                OfficeXmlNode current = RelativeSize(horizontal: true);
                if (!current.IsNone) current.Remove();
            } else {
                OfficeXmlNode relative = EditRelativeSize(horizontal: true);
                relative.SetAttribute("relativeFrom", WordDrawingPosition.Token(value.Value));
                OfficeXmlNode percentage = EditPercentage(relative, horizontal: true);
                if (string.IsNullOrWhiteSpace(percentage.InnerText)) percentage.SetInnerText("0");
            }
            MarkChanged();
        }
    }

    /// <summary>Gets or sets the physical width of the box.</summary>
    public OfficeLength Width {
        get => OfficeLength.Emus(Frame.Child(WordXml.Wp, "extent").Int64Attribute("cx") ?? 0L);
        set => WriteExtent("cx", value);
    }

    /// <summary>Gets or sets the physical height of the box.</summary>
    public OfficeLength Height {
        get => OfficeLength.Emus(Frame.Child(WordXml.Wp, "extent").Int64Attribute("cy") ?? 0L);
        set => WriteExtent("cy", value);
    }

    private void WriteExtent(string direction, OfficeLength value) {
        OfficeXmlNode frame = Frame;
        if (frame.IsNone) return;
        OfficeXmlNode extent = frame.Child(WordXml.Wp, "extent");
        if (extent.IsNone) {
            OfficeXmlNode before = frame.Child(WordXml.Wp, "effectExtent");
            if (before.IsNone) before = frame.Child(WordXml.Wp, "docPr");
            OfficeXmlNode element = frame.CreateElement(WordXml.Wp, "extent");
            extent = before.IsNone ? WordParagraph.InsertBeforeTerminalExtension(frame, element) : frame.InsertBefore(element, before);
            extent.SetAttribute("cx", "0");
            extent.SetAttribute("cy", "0");
        }
        extent.SetInt64Attribute(direction, value.ToEmus());
        MarkChanged();
    }

    /// <summary>Gets or sets the DrawingML solid RGB fill.</summary>
    public OfficeColor? FillColor {
        get {
            string? value = ShapePropertiesNode.Child(WordXml.A, "solidFill").Child(WordXml.A, "srgbClr").Attribute("val");
            return value != null && OfficeColor.TryParse(value, OfficeColorSyntax.Hex, out OfficeColor color) ? color : null;
        }
        set {
            OfficeXmlNode properties = ShapePropertiesNode;
            if (properties.IsNone) return;
            if (value.HasValue) WordShape.ReplaceDrawingFill(properties, value.Value, _document, stroke: false);
            else properties.RemoveChildren(WordXml.A, "solidFill");
            MarkChanged();
        }
    }

    /// <summary>Gets or sets the DrawingML anchor stacking order.</summary>
    public uint ZOrder {
        get => AnchorNode.UInt32Attribute("relativeHeight") ?? 0U;
        set {
            OfficeXmlNode anchor = AnchorNode;
            if (!anchor.IsNone) anchor.SetUInt32Attribute("relativeHeight", value);
            MarkChanged();
        }
    }

    /// <summary>Removes the text box from its run.</summary>
    public void Remove() {
        OfficeXmlNode occurrence = Occurrence;
        if (occurrence.IsNone) return;
        if (occurrence.Is(WordXml.W, "drawing")) {
            OfficeXmlNode alternate = occurrence.Ancestor(WordXml.Mc, "AlternateContent");
            if (WordAlternateContentResolver.SelectBranch(alternate).SelectedChildren().SequenceEqual(new[] { occurrence }))
                occurrence = alternate;
        } else if (occurrence.Is(WordXml.V, "textbox")) {
            OfficeXmlNode shape = VmlShapeNode;
            if (!shape.IsNone && shape.Child(WordXml.V, "imagedata").IsNone) occurrence = shape;
        }
        OfficeXmlNode parent = occurrence.Parent;
        MarkChanged();
        if (!parent.IsNone) _document.RemoveContentWithOwnedParts(occurrence);
        if (parent.Is(WordXml.W, "pict") && !parent.FirstChild.Exists) {
            occurrence = parent;
            parent = parent.Parent;
            occurrence.Remove();
        }
        if (parent.Is(WordXml.W, "r") && !parent.Elements().Any(node => !node.Is(WordXml.W, "rPr"))) {
            occurrence = parent;
            parent = parent.Parent;
            occurrence.Remove();
        }
        if (parent.Is(WordXml.W, "p") && parent.WChild("pPr").WChild("sectPr").IsNone &&
            !parent.Elements().Any(node => !node.Is(WordXml.W, "pPr"))) parent.Remove();
    }

    private void MarkChanged() => _paragraph.MarkInlineEdit(Occurrence);
}
