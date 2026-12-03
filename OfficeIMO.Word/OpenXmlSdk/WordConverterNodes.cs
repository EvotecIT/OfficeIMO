using System.Runtime.CompilerServices;
using DocumentFormat.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Wps = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

namespace OfficeIMO.Word;

/// <summary>
/// The elements and parts of a document as <see cref="OfficeXmlNode"/> handles, for the converter packages
/// (<c>OfficeIMO.Word.Pdf</c>, <c>.Html</c>, <c>.Rtf</c>, <c>.Markdown</c>). Converters read documents through these and
/// <see cref="OpenXml.WordXml"/> only, so they name no Open XML SDK type.
/// </summary>
/// <remarks>
/// While the model keeps SDK elements, every handle here wraps the SDK element, which opens the SDK package as the
/// model's own members do; handles from different accessors then compare equal when they are the same element. This
/// file is the converters' only path to the SDK: it shrinks as the model moves to OfficeIMO's own tree.
/// </remarks>
internal static partial class WordConverterNodes {
    // Every adapter wraps the model's SDK element through Wrap. Once the engine holds an element as an OfficeXmlNode,
    // the overload below turns the old wrapping call into a build error, instead of a node boxed as an SDK element.
    private static OfficeXmlNode Wrap(object? sdkElement) => OfficeXmlNode.FromSdk(sdkElement);

    [Obsolete("The model already holds this element as an OfficeXmlNode: return it instead of wrapping it.", error: true)]
    private static OfficeXmlNode Wrap(OfficeXmlNode node) => node;

    // ---- Document parts -------------------------------------------------------------------------------------------

    /// <summary>The <c>w:document</c> element.</summary>
    internal static OfficeXmlNode DocumentNode(this WordDocument document) =>
        OwnedModelOf(document) is { } model ? OwnedDocumentNode(model) : Wrap(document._document);

    /// <summary>The <c>w:body</c> element, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode BodyNode(this WordDocument document) =>
        OwnedModelOf(document) is { } model ? OwnedBodyNode(model) : Wrap(document._document?.Body);

    /// <summary>The body of the main part's current root, which follows a root the caller replaced, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode MainBodyNode(this WordDocument document) =>
        OwnedModelOf(document) is { } model ? OwnedBodyNode(model) : Wrap(document.TryGetBodyRoot());

    private static MainDocumentPart? Main(WordDocument? document) => document?._wordprocessingDocument?.MainDocumentPart;

    /// <summary>The <c>w:settings</c> root, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode SettingsNode(this WordDocument? document) =>
        OwnedModelOf(document) != null
            ? OwnedMainPartRoot(document!, WordPackageView.SettingsRelationshipType, WordXml.W, "settings")
            : Wrap(Main(document)?.DocumentSettingsPart?.Settings);

    /// <summary>
    /// The <c>w:styles</c> root, or <see cref="OfficeXmlNode.None"/>. Reading it loads the whole styles part; style
    /// lookups go through <see cref="WordStyleCatalog"/>, which streams it, and <see cref="HasStylesPart"/> tells
    /// whether there is one.
    /// </summary>
    internal static OfficeXmlNode StylesNode(this WordDocument? document) =>
        OwnedModelOf(document) != null
            ? OwnedMainPartRoot(document!, WordPackageView.StylesRelationshipType, WordXml.W, "styles")
            : Wrap(Main(document)?.StyleDefinitionsPart?.Styles);

    /// <summary>Whether the document has a styles part, without loading it.</summary>
    internal static bool HasStylesPart(this WordDocument? document) => OwnedModelOf(document) != null
        ? OwnedMainHasPart(document!, WordPackageView.StylesRelationshipType)
        : Main(document)?.StyleDefinitionsPart != null;

    /// <summary>The <c>w:numbering</c> root, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode NumberingNode(this WordDocument? document) =>
        OwnedModelOf(document) != null
            ? OwnedMainPartRoot(document!, WordPackageView.NumberingRelationshipType, WordXml.W, "numbering")
            : Wrap(Main(document)?.NumberingDefinitionsPart?.Numbering);

    /// <summary>The <c>w:footnotes</c> root, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode FootnotesNode(this WordDocument? document) =>
        OwnedModelOf(document) != null
            ? OwnedMainPartRoot(document!, WordPackageView.FootnotesRelationshipType, WordXml.W, "footnotes")
            : Wrap(Main(document)?.FootnotesPart?.Footnotes);

    /// <summary>The <c>w:endnotes</c> root, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode EndnotesNode(this WordDocument? document) =>
        OwnedModelOf(document) != null
            ? OwnedMainPartRoot(document!, WordPackageView.EndnotesRelationshipType, WordXml.W, "endnotes")
            : Wrap(Main(document)?.EndnotesPart?.Endnotes);

    /// <summary>The <c>w:comments</c> root, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode CommentsNode(this WordDocument? document) =>
        OwnedModelOf(document) != null
            ? OwnedMainPartRoot(document!, WordPackageView.CommentsRelationshipType, WordXml.W, "comments")
            : Wrap(Main(document)?.WordprocessingCommentsPart?.Comments);

    /// <summary>The <c>w:fonts</c> root of the font table, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode FontTableNode(this WordDocument? document) =>
        OwnedModelOf(document) != null
            ? OwnedMainPartRoot(document!, WordPackageView.FontTableRelationshipType, WordXml.W, "fonts")
            : Wrap(Main(document)?.FontTablePart?.Fonts);

    /// <summary>The <c>a:theme</c> root, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode ThemeNode(this WordDocument? document) =>
        OwnedModelOf(document) != null
            ? OwnedMainPartRoot(document!, WordPackageView.ThemeRelationshipType, WordXml.A, "theme")
            : Wrap(Main(document)?.ThemePart?.Theme);

    // ---- Parts and relationships ----------------------------------------------------------------------------------

    /// <summary>The root element of the part that holds <paramref name="element"/>.</summary>
    internal static OfficeXmlNode PartRoot(this OfficeXmlNode element) =>
        element.Tree != null ? OwnedPartRoot(element) : Wrap((PartOf(element))?.RootElement);

    /// <summary>The root element of the part <paramref name="relationshipId"/> names from the part that holds <paramref name="element"/>.</summary>
    internal static OfficeXmlNode RelatedPartRoot(this OfficeXmlNode element, string? relationshipId) =>
        element.Tree != null ? OwnedRelatedPart(element, relationshipId)?.Root ?? default : Wrap(RelatedPart(element, relationshipId)?.RootElement);

    /// <summary>The root element of the part <paramref name="relationshipId"/> names from the main document part.</summary>
    internal static OfficeXmlNode RelatedPartRoot(this WordDocument document, string? relationshipId) => OwnedModelOf(document) != null
        ? string.IsNullOrEmpty(relationshipId) ? default : WordPackageView.For(document).Main?.GetPartById(relationshipId!)?.Root ?? default
        : Wrap(TryGetPart(Main(document), relationshipId)?.RootElement);

    /// <summary>
    /// Whether <paramref name="relationshipId"/> names an image part from the part that holds <paramref name="element"/>;
    /// <paramref name="bytes"/> is its content, or null when it holds more than <paramref name="maxBytes"/>.
    /// </summary>
    internal static bool TryGetRelatedImagePartBytes(this OfficeXmlNode element, string? relationshipId, long maxBytes, out byte[]? bytes) {
        bytes = null;
        if (element.Tree != null) {
            WordPartView? owner = WordPackageView.OwnedPartContaining(element);
            if (owner == null || string.IsNullOrEmpty(relationshipId)
                || owner.PartRelationshipType(relationshipId!) != WordPackageView.ImageRelationshipType
                || owner.GetPartById(relationshipId!) is not { } ownedPart) return false;
            bytes = ReadOwnedPartBytes(ownedPart, maxBytes);
            return true;
        }
        if (RelatedPart(element, relationshipId) is not ImagePart part) return false;
        bytes = ReadPartBytes(part, maxBytes);
        return true;
    }

    private static byte[]? ReadPartBytes(OpenXmlPart? part, long maxBytes) {
        if (part == null || maxBytes < 0L) return null;
        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        if (stream.CanSeek && stream.Length > maxBytes) return null;
        using var copy = new MemoryStream();
        byte[] buffer = new byte[81920];
        long total = 0L;
        int read;
        while ((read = stream.Read(buffer, 0, buffer.Length)) > 0) {
            total += read;
            if (total > maxBytes) return null;
            copy.Write(buffer, 0, read);
        }
        return copy.ToArray();
    }

    private static OpenXmlPart? PartOf(OfficeXmlNode element) =>
        element.SdkElement is { } sdk ? OfficeSdkXml.PartOf(sdk) as OpenXmlPart : null;

    private static OpenXmlPart? RelatedPart(OfficeXmlNode element, string? relationshipId) =>
        TryGetPart(PartOf(element), relationshipId);

    private static OpenXmlPart? TryGetPart(OpenXmlPart? part, string? relationshipId) {
        if (part == null || string.IsNullOrEmpty(relationshipId)) return null;
        return part.TryGetPartById(relationshipId!, out OpenXmlPart? related) ? related : null;
    }

    // ---- Model objects --------------------------------------------------------------------------------------------

    /// <summary>The paragraph's <c>w:p</c>.</summary>
    internal static OfficeXmlNode Node(this WordParagraph paragraph) => paragraph.ParagraphNode;

    /// <summary>The paragraph's <c>w:pPr</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode ParagraphPropertiesNode(this WordParagraph paragraph) =>
        paragraph.ParagraphNode.Child(WordXml.W, "pPr");

    /// <summary>The run this paragraph object stands for, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode RunNode(this WordParagraph paragraph) => paragraph.InlineRunNode;

    /// <summary>The run properties this paragraph object reads, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode RunPropertiesNode(this WordParagraph paragraph) => paragraph.InlineRunNode.Child(WordXml.W, "rPr");

    /// <summary>The hyperlink this paragraph object stands in, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode HyperlinkNode(this WordParagraph paragraph) => paragraph.InlineHyperlinkNode;

    /// <summary>The table's <c>w:tbl</c>.</summary>
    internal static OfficeXmlNode Node(this WordTable table) => table.TableNode;

    /// <summary>The table's <c>w:tblPr</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode PropertiesNode(this WordTable table) => table.TableNode.Child(WordXml.W, "tblPr");

    /// <summary>The row's <c>w:tr</c>.</summary>
    internal static OfficeXmlNode Node(this WordTableRow row) => row.RowNode;

    /// <summary>The cell's <c>w:tc</c>.</summary>
    internal static OfficeXmlNode Node(this WordTableCell cell) => cell.CellNode;

    /// <summary>The cell's <c>w:tcPr</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode PropertiesNode(this WordTableCell cell) => cell.CellNode.Child(WordXml.W, "tcPr");

    /// <summary>The section's <c>w:sectPr</c>.</summary>
    internal static OfficeXmlNode Node(this WordSection section) => section.SectionNode;

    /// <summary>The <c>w:hdr</c> or <c>w:ftr</c> root of the header or footer, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode Node(this WordHeaderFooter headerFooter) => headerFooter.StoryRoot;

    /// <summary>The image's <c>w:drawing</c>, or <see cref="OfficeXmlNode.None"/> for a VML image.</summary>
    internal static OfficeXmlNode DrawingNode(this WordImage image) => image.ImageDrawingNode;

    /// <summary>The image's VML <c>v:shape</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode VmlShapeNode(this WordImage image) => image.ImageVmlNode;

    /// <summary>The element that places the image in the story: its VML shape or its drawing.</summary>
    internal static OfficeXmlNode OccurrenceNode(this WordImage image) => image.OccurrenceNode;

    /// <summary>The chart's <c>w:drawing</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode DrawingNode(this WordChart chart) => chart.DrawingElement;

    /// <summary>The <c>c:chartSpace</c> root of the chart part, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode ChartSpaceNode(this WordChart chart) => chart.ChartSpaceRoot;

    /// <summary>The SmartArt's <c>w:drawing</c>.</summary>
    internal static OfficeXmlNode DrawingNode(this WordSmartArt smartArt) => smartArt.DrawingNode;

    /// <summary>The text box's <c>w:drawing</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode DrawingNode(this WordTextBox textBox) => textBox.DrawingNode;

    /// <summary>The text box's <c>wp:anchor</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode AnchorNode(this WordTextBox textBox) => textBox.AnchorNode;

    /// <summary>The text box's <c>w:txbxContent</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode ContentNode(this WordTextBox textBox) => textBox.BoxContentNode;

    /// <summary>The text box shape's <c>wps:spPr</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode ShapePropertiesNode(this WordTextBox textBox) => textBox.ShapePropertiesNode;

    /// <summary>The text box shape's <c>wps:bodyPr</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode TextBodyPropertiesNode(this WordTextBox textBox) => textBox.BodyPropertiesNode;

    /// <summary>The shape's <c>w:drawing</c>, or <see cref="OfficeXmlNode.None"/> for a VML shape.</summary>
    internal static OfficeXmlNode DrawingNode(this WordShape shape) => shape.ShapeDrawingNode;

    /// <summary>The shape's <c>wps:wsp</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode WpsShapeNode(this WordShape shape) => shape.DrawingShapeNode;

    /// <summary>The run that holds the shape, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode RunNode(this WordShape shape) => shape.ShapeRunNode;

    /// <summary>The content control's <c>w:sdt</c> block.</summary>
    internal static OfficeXmlNode SdtBlockNode(this WordStructuredDocumentTag tag) => tag.BlockNode;

    /// <summary>The cover page's <c>w:sdt</c> block.</summary>
    internal static OfficeXmlNode SdtBlockNode(this WordCoverPage coverPage) => coverPage.SdtNode;

    /// <summary>The table of contents' <c>w:sdt</c> block.</summary>
    internal static OfficeXmlNode SdtBlockNode(this WordTableOfContent tableOfContent) => tableOfContent.SdtNode;

    /// <summary>The shape's VML <c>v:line</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode VmlLineNode(this WordShape shape) => shape.VmlShapeNode.Is(WordXml.V, "line") ? shape.VmlShapeNode : default;

    /// <summary>The shape's VML <c>v:polyline</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode VmlPolygonNode(this WordShape shape) => shape.VmlShapeNode.Is(WordXml.V, "polyline") ? shape.VmlShapeNode : default;

    /// <summary>The shape's VML <c>v:oval</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode VmlOvalNode(this WordShape shape) => shape.VmlShapeNode.Is(WordXml.V, "oval") ? shape.VmlShapeNode : default;

    /// <summary>The shape's VML <c>v:roundrect</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode VmlRoundRectangleNode(this WordShape shape) => shape.VmlShapeNode.Is(WordXml.V, "roundrect") ? shape.VmlShapeNode : default;

    /// <summary>The URI of the chart's part, as text, or null.</summary>
    internal static string? ChartPartUri(this WordChart chart) => chart.ChartPartName;

    /// <summary>The inline content control (<c>w:sdt</c>) this paragraph object stands for, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode SdtRunNode(this WordParagraph paragraph) => paragraph.InlineControl;

    /// <summary>The run properties the hyperlink's run carries, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode RunPropertiesNode(this WordHyperLink hyperlink) => hyperlink.PropertiesNode;

    /// <summary>The style's <c>w:style</c> element, parsed when first asked for.</summary>
    internal static OfficeXmlNode ElementNode(this WordStyleDefinitionsReader.StyleDefinition style) => style.Node;

    /// <summary>The <c>w:docDefaults</c> of the style catalog, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode DocumentDefaultsNode(this WordStyleCatalog catalog) => catalog.DocumentDefaultsNode;

    /// <summary>The <c>w:docDefaults</c> of the document's styles, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode DocumentDefaultsNode(this WordDocument document) =>
        WordStyleCatalog.For(document).DocumentDefaultsNode;

    /// <summary>The <c>w:tabs</c> of the paragraph's numbering level, or <see cref="OfficeXmlNode.None"/>.</summary>

    /// <summary>The element the field was read from.</summary>
    internal static OfficeXmlNode SourceNode(this WordFieldInventory.FieldInfoCandidate field) => field.Source;

    // ---- Run content ----------------------------------------------------------------------------------------------

    /// <summary>The run's direct content with the active markup-compatibility branch selected.</summary>
    internal static IEnumerable<OfficeXmlNode> EffectiveRunContentNodes(this WordParagraph paragraph) {
        foreach (OpenXmlElement child in paragraph.EnumerateEffectiveRunContent()) yield return Wrap(child);
    }

    /// <summary>The source children a run view projects, or null when it shows the whole source run.</summary>
    internal static IReadOnlyList<OfficeXmlNode>? VisibleRunSourceChildNodes(this WordParagraph paragraph) =>
        paragraph.VisibleRunSourceChildren;

    /// <summary>
    /// The run content a run view shows: its visible source children when it was narrowed to them, otherwise every
    /// child of its run.
    /// </summary>
    internal static IEnumerable<OfficeXmlNode> ProjectedRunChildNodes(this WordParagraph run) =>
        run.VisibleRunSourceChildren ?? run.InlineRunNode.Elements();

    /// <summary>The branch of an <c>mc:AlternateContent</c> Word selects, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode SelectAlternateContentBranch(OfficeXmlNode alternateContent) =>
        alternateContent.Is(WordXml.Mc, "AlternateContent") && alternateContent.IsModelElement()
            ? WordAlternateContentResolver.SelectBranch(alternateContent)
            : default;

    /// <summary>The text of the Office Math below <paramref name="element"/>.</summary>
    internal static string MathText(OfficeXmlNode element) => WordMath.GetText(element);

    // ---- Model views over nodes -----------------------------------------------------------------------------------

    /// <summary>
    /// Whether the model has an object for <paramref name="element"/>. Walks that match elements by name also reach
    /// elements the package holds untyped, inside unknown or ignorable markup (a <c>w:p</c> in a vendor wrapper, for
    /// example); the model can't wrap those (<see cref="ParagraphView"/> and the other views need a typed element), and
    /// its own typed walks never return them. An element of OfficeIMO's own tree qualifies unless it sits in, or inside,
    /// an element with no namespace or one that is neither ECMA-376 nor an Office extension, as the SDK reads such markup
    /// untyped.
    /// </summary>
    internal static bool IsModelElement(this OfficeXmlNode element) {
        if (!element.Exists) return false;
        if (element.Tree == null) return element.SdkElement is not OpenXmlUnknownElement;
        for (OfficeXmlNode current = element; !current.IsNone; current = current.Parent) {
            int namespaceId = current.NamespaceId;
            if (namespaceId != OfficeXmlNamespaces.None && namespaceId < OfficeXmlNamespaces.FirstDynamic) continue;
            // An element with no namespace, such as one whose prefix the part never declares, is foreign markup too.
            if (!current.NamespaceUri.StartsWith(OfficeExtensionNamespacePrefix, StringComparison.Ordinal)) return false;
        }
        return true;
    }

    private const string OfficeExtensionNamespacePrefix = "http://schemas.microsoft.com/office/";

    internal static OfficeXmlNode CloneSdkShell(OfficeXmlNode element) =>
        Wrap(((OpenXmlElement)element.SdkElement!).CloneNode(deep: false));

    internal static bool HasSdkAnnotations(OfficeXmlNode element) =>
        element.SdkElement is OpenXmlElement sdk && sdk.ChildElements.Any(child => child is OpenXmlMiscNode);

    internal static void UnwrapSdkNode(OfficeXmlNode node) {
        var element = (OpenXmlElement)node.SdkElement!;
        OpenXmlElement parent = element.Parent!;
        foreach (OpenXmlElement child in element.ChildElements.ToArray()) {
            child.Remove();
            parent.InsertBefore(child, element);
        }
        element.Remove();
    }

    /// <summary>
    /// The <c>w:</c> descendants named <paramref name="localName"/> the model can wrap, in document order: the elements
    /// the model's own typed walks return.
    /// </summary>
    internal static IEnumerable<OfficeXmlNode> ModelDescendants(this OfficeXmlNode element, string localName) =>
        OpenXml.WordXml.DescendantElements(element, OpenXml.WordXml.W, localName).Where(IsModelElement);

    /// <summary>A live paragraph handle over a <c>w:p</c>, optionally standing for a bookmark in it.</summary>
    internal static WordParagraph ParagraphView(this WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode bookmarkStart = default) {
        paragraph = document.TrackRetainedNode(paragraph);
        if (paragraph.Tree is { } tree)
            return WordParagraph.CreateOwned(document, tree, paragraph.Node, bookmark: bookmarkStart.Node);

        WordParagraph view = WordParagraph.Wrap(document, paragraph);
        if (bookmarkStart.SdkElement is W.BookmarkStart start) view._bookmarkStart = start;
        return view;
    }

    /// <summary>A paragraph object over a new, detached, empty <c>w:p</c>.</summary>
    internal static WordParagraph CreateDetachedParagraphView(this WordDocument document) => new(document, new W.Paragraph());

    /// <summary>
    /// A run object over <paramref name="run"/> in <paramref name="paragraph"/>, optionally inside a hyperlink and
    /// showing <paramref name="visibleRun"/> projected from <paramref name="visibleRunSourceChildren"/>.
    /// </summary>
    internal static WordParagraph RunView(this WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode run,
        OfficeXmlNode hyperlink = default, OfficeXmlNode visibleRun = default,
        IReadOnlyList<OfficeXmlNode>? visibleRunSourceChildren = null) {
        if (paragraph.Tree != null) {
            WordParagraph view = hyperlink.Exists
                ? WordParagraph.WrapHyperlink(document, paragraph, hyperlink, run)
                : WordParagraph.Wrap(document, paragraph, run);
            view.VisibleRunNode = visibleRun;
            view.VisibleRunSourceChildren = visibleRunSourceChildren;
            return view;
        }
        return new(document, (W.Paragraph)paragraph.SdkElement!, (W.Run)run.SdkElement!) {
            _hyperlink = (W.Hyperlink?)hyperlink.SdkElement,
            VisibleRunNode = visibleRun,
            VisibleRunSourceChildren = visibleRunSourceChildren
        };
    }

    /// <summary>A paragraph object over an inline content control in <paramref name="paragraph"/>.</summary>
    internal static WordParagraph SdtRunView(this WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode sdtRun) =>
        paragraph.Tree != null
            ? WordParagraph.WrapContentControl(document, paragraph, sdtRun)
            : new(document, (W.Paragraph)paragraph.SdkElement!, (W.SdtRun)sdtRun.SdkElement!);

    /// <summary>
    /// A paragraph object for the paragraph mark: a detached run that carries a copy of the mark's run properties,
    /// so the mark's font, size and emphasis resolve as an ordinary run's.
    /// </summary>
    internal static WordParagraph ParagraphMarkRunView(this WordParagraph paragraph) {
        OfficeXmlNode paragraphNode = paragraph.ParagraphNode;
        if (paragraphNode.Tree is { } tree) {
            // A detached run in the paragraph's own tree, so the package is not changed.
            OfficeXmlNode run = paragraphNode.CreateElement(WordXml.W, "r");
            OfficeXmlNode runProperties = run.Append(run.CreateElement(WordXml.W, "rPr"));
            foreach (OfficeXmlNode property in paragraphNode.Child(WordXml.W, "pPr").Child(WordXml.W, "rPr").Elements()) {
                runProperties.Append(property.Clone());
            }
            return WordParagraph.CreateOwned(paragraph._document, tree, paragraphNode.Node, run.Node);
        }
        var properties = new W.RunProperties();
        W.ParagraphMarkRunProperties? mark = paragraph._paragraph.ParagraphProperties?.ParagraphMarkRunProperties;
        if (mark != null) {
            foreach (OpenXmlElement property in mark.ChildElements) properties.Append(property.CloneNode(true));
        }
        return new WordParagraph(paragraph._document, paragraph._paragraph, new W.Run(properties));
    }

    /// <summary>
    /// A detached paragraph with one run of <paramref name="text"/> in style <paramref name="styleId"/>, its built-in style
    /// reference localized as the document stores it, for measuring the formatting a style gives.
    /// </summary>
    internal static WordParagraph CreateDetachedStyledParagraph(this WordDocument document, string styleId, string text) {
        var paragraph = new W.Paragraph(
            new W.ParagraphProperties(new W.ParagraphStyleId { Val = styleId }),
            new W.Run(new W.Text(text)));
        document.LocalizeBuiltInStyleReferences(Wrap(paragraph));
        return new WordParagraph(document, paragraph, paragraph.GetFirstChild<W.Run>()!);
    }

    /// <summary>The canonical paragraph views of a <c>w:p</c>, bookmarks included.</summary>
    internal static List<WordParagraph> ConvertParagraphNodeToWordParagraphs(this WordDocument document, OfficeXmlNode paragraph) =>
        document.ConvertParagraphNodeToWordParagraphs(paragraph, default);

    internal static List<WordParagraph> ConvertParagraphNodeToWordParagraphs(this WordDocument document, OfficeXmlNode paragraph,
        CancellationToken cancellationToken) =>
        paragraph.Tree != null
            ? WordOwnedParagraphs.ProjectParagraph(document, paragraph)
            : WordSection.ConvertParagraphToWordParagraphs(document, (W.Paragraph)paragraph.SdkElement!, cancellationToken: cancellationToken);

    /// <summary>A table object for a <c>w:tbl</c>.</summary>
    internal static WordTable CreateTable(WordDocument document, OfficeXmlNode table) => new(document, table);

    /// <summary>A read-only table view over a <c>w:tbl</c> that builds no child objects up front.</summary>
    internal static WordTable ReadOnlyTableView(this WordDocument document, OfficeXmlNode table) =>
        new(document, table, readOnly: true);

    /// <summary>A shape object for a drawing in a run of a paragraph.</summary>
    internal static WordShape CreateShape(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode run, OfficeXmlNode drawing) =>
        new(WordParagraph.Wrap(document, paragraph, run), drawing);

    /// <summary>
    /// A shape for one <c>wps:wsp</c> of a DrawingML group, read in the run and drawing that hold the group, as
    /// <see cref="WordShape"/>'s own constructor builds it.
    /// </summary>
    internal static WordShape CreateGroupChildShape(WordParagraph run, OfficeXmlNode drawing, OfficeXmlNode wpsShape) =>
        new(run, drawing, wpsShape);

    /// <summary>
    /// A tab stop of <paramref name="paragraph"/> over a detached copy of a <c>w:tab</c>. An alignment or leader token
    /// the schema doesn't define is left out of the copy, so it reads as missing.
    /// </summary>
    internal static WordTabStop DetachedTabStop(WordParagraph paragraph, OfficeXmlNode tabStop) =>
        WordTabStop.FromDetachedCopy(paragraph, tabStop);

    // ---- Detached elements ----------------------------------------------------------------------------------------

    /// <summary>A new, detached, empty <c>w:p</c>.</summary>
    internal static OfficeXmlNode CreateDetachedParagraph() => Wrap(new W.Paragraph());

    /// <summary>A new, detached, empty <c>w:r</c>.</summary>
    internal static OfficeXmlNode CreateDetachedRun() => Wrap(new W.Run());

    /// <summary>A new, detached <c>w:t</c> holding <paramref name="text"/> with spaces preserved.</summary>
    internal static OfficeXmlNode CreateDetachedPreservedText(string text) =>
        Wrap(new W.Text(text) { Space = SpaceProcessingModeValues.Preserve });

    /// <summary>A detached copy of the element with its attributes and no children, as the SDK's <c>CloneNode(false)</c>.</summary>
    internal static OfficeXmlNode CloneShallow(this OfficeXmlNode element) {
        if (element.SdkElement is OpenXmlElement sdk) return Wrap(sdk.CloneNode(false));
        OfficeXmlNode copy = element.Clone();
        for (OfficeXmlNode child = copy.FirstChild; !child.IsNone; child = copy.FirstChild) child.Remove();
        return copy;
    }

    /// <summary>Lets detached paragraph copies resolve the list information of the paragraphs they were copied from.</summary>
    internal static IDisposable UseListParagraphAliases(WordDocument document, IReadOnlyDictionary<OfficeXmlNode, OfficeXmlNode> copiesToSources) =>
        WordDocumentTraversal.UseListParagraphAliases(document, copiesToSources);

    /// <summary>
    /// Lets the detached copy <paramref name="root"/> resolve its relationships against the part that holds
    /// <paramref name="source"/>.
    /// </summary>
    internal static IDisposable UseDetachedOwner(OfficeXmlNode root, WordDocument document, OfficeXmlNode source) {
        if (root.Tree != null) {
            WordPartView? part = WordPackageView.PartContaining(document, source);
            return part == null ? NoScope.Instance : WordPackageView.UseDetachedOwner(root, part);
        }
        return WordPartOwnership.UseDetachedOwner((OpenXmlElement)root.SdkElement!,
            WordPartOwnership.Resolve(document, (OpenXmlElement)source.SdkElement!));
    }

    private sealed class NoScope : IDisposable {
        internal static readonly NoScope Instance = new();
        public void Dispose() { }
    }

    // ---- Complex-field visibility ---------------------------------------------------------------------------------

    /// <summary>The complex-field visibility at the start of <paramref name="paragraph"/>.</summary>
    internal static WordComplexFieldRunVisibility FieldVisibilityForParagraph(OfficeXmlNode paragraph) =>
        WordComplexFieldRunVisibility.ForParagraph(paragraph);

    /// <summary>Whether no enclosing field hides <paramref name="element"/>.</summary>
    internal static bool IsFieldVisibleBefore(OfficeXmlNode element) =>
        WordComplexFieldRunVisibility.IsVisibleBefore(element);

    /// <summary>The <c>w:fldChar</c> that began the innermost open field, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode BeginMarkerNode(this WordComplexFieldRunVisibility visibility) =>
        visibility.CurrentState?.BeginMarker ?? default;

    /// <summary>
    /// The visible form of <paramref name="run"/>: the run itself, a projection holding only its visible children, or
    /// <see cref="OfficeXmlNode.None"/> when a field hides it.
    /// </summary>
    internal static OfficeXmlNode GetVisibleRunNode(this WordComplexFieldRunVisibility visibility, OfficeXmlNode run,
        out IReadOnlyList<OfficeXmlNode>? visibleSourceChildren) {
        return visibility.GetVisibleRun(run, out visibleSourceChildren);
    }

    /// <summary>Advances the field state past the run, observing its field characters.</summary>
    internal static void ObserveRun(this WordComplexFieldRunVisibility visibility, OfficeXmlNode run) =>
        visibility.GetVisibleRun(run);

    /// <summary>Carries the source paragraph's field state onto the fragments split at the boundary.</summary>
    internal static void PreserveFragmentContext(OfficeXmlNode source, OfficeXmlNode before, OfficeXmlNode after, OfficeXmlNode boundary) =>
        WordComplexFieldRunVisibility.PreserveFragmentContext(source, before, after, boundary);

    // ---- Equations and content controls ---------------------------------------------------------------------------

    /// <summary>The visible equations of <paramref name="paragraph"/>, in child order.</summary>
    internal static IReadOnlyList<WordEquationOccurrence> EquationOccurrences(this WordDocument document, OfficeXmlNode paragraph) =>
        WordEquation.GetOccurrences(document, paragraph);

    /// <summary>
    /// The children of <paramref name="element"/> as the model counts them, XML comments and processing instructions
    /// included: <see cref="WordEquationOccurrence.StartChildIndex"/> indexes this sequence, and the element budget and
    /// cell-placeholder checks see those nodes too.
    /// </summary>
    internal static List<OfficeXmlNode> ChildNodesIncludingMarkup(OfficeXmlNode element) =>
        element.SdkElement is OpenXmlElement sdk ? sdk.ChildElements.Select(child => Wrap(child)).ToList() : element.Elements().ToList();

    /// <summary>The first child, an XML comment or processing instruction included.</summary>
    internal static OfficeXmlNode FirstChildIncludingMarkup(OfficeXmlNode element) =>
        element.SdkElement is OpenXmlElement sdk ? Wrap(sdk.FirstChild) : element.FirstChild;

    /// <summary>The next sibling, an XML comment or processing instruction included.</summary>
    internal static OfficeXmlNode NextSiblingIncludingMarkup(OfficeXmlNode element) =>
        element.SdkElement is OpenXmlElement sdk ? Wrap(sdk.NextSibling()) : element.NextSibling;

    /// <summary>
    /// Whether an XML comment or processing instruction sits right before <paramref name="element"/>. The owned tree
    /// keeps that markup beside the element rather than as a sibling node, so <see cref="NextSiblingIncludingMarkup"/>
    /// steps over it there.
    /// </summary>
    internal static bool HasMarkupBefore(OfficeXmlNode element) =>
        element.Tree is { } tree && tree.MarkupGap(element.Node, leading: true) is { } gap && Array.IndexOf(gap, (byte)'<') >= 0;

    /// <summary>The first <c>w:</c> child with this name that is a model element, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode ModelChild(this OfficeXmlNode element, string localName) =>
        element.Elements(OpenXml.WordXml.W, localName).FirstOrDefault(IsModelElement);

    /// <summary>The <c>w:</c> children with this name that are model elements.</summary>
    internal static IEnumerable<OfficeXmlNode> ModelChildren(this OfficeXmlNode element, string localName) =>
        element.Elements(OpenXml.WordXml.W, localName).Where(IsModelElement);

    /// <summary>The next <c>w:</c> sibling with this name that is a model element, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode NextModelSibling(this OfficeXmlNode element, string localName) {
        for (OfficeXmlNode sibling = element.NextSibling; sibling.Exists; sibling = sibling.NextSibling) {
            if (sibling.IsW(localName) && sibling.IsModelElement()) return sibling;
        }
        return default;
    }

    /// <summary>
    /// The text a code block takes from a run child: <c>w:t</c> text, a tab character, a text-wrapping break or a carriage
    /// return, each as the model types it (a <c>w:tab</c> tab stop is not a tab character). Null for anything else.
    /// </summary>
    internal static string? CodeRunChildText(OfficeXmlNode child) {
        if (child.SdkElement is { } sdk) {
            return sdk switch {
                W.Text text => text.Text,
                W.TabChar => "\t",
                W.Break lineBreak when lineBreak.Type == null || lineBreak.Type.Value == W.BreakValues.TextWrapping => "\n",
                W.CarriageReturn => "\n",
                _ => null
            };
        }
        if (child.NamespaceId != WordXml.W) return null;
        return child.LocalName switch {
            "t" => child.InnerText,
            "tab" when !child.Parent.IsW("tabs") => "\t",
            "br" when child.WAttr("type") is null or "textWrapping" => "\n",
            "cr" => "\n",
            _ => null
        };
    }

    /// <summary>
    /// Whether the element is an inline content control as the model types it. The SDK also types a <c>w:sdt</c> under a
    /// run-level <c>w14:conflictIns</c> or <c>w14:conflictDel</c> as one, which <see cref="OpenXml.WordXml.IsRunContentControl"/>
    /// leaves out for the PDF converter.
    /// </summary>
    internal static bool IsInlineContentControl(OfficeXmlNode element) =>
        element.SdkElement is { } sdk ? sdk is W.SdtRun : OpenXml.WordXml.IsRunContentControl(element);

    /// <summary>Whether the element is a block content control as the model types it (<c>SdtBlock</c>).</summary>
    internal static bool IsBlockContentControl(OfficeXmlNode element) =>
        element.SdkElement is { } sdk ? sdk is W.SdtBlock : element.ContentControlLevel() == OpenXml.WordContentControlLevel.Block;

    /// <summary>Whether the element backs the equation, as <see cref="WordEquation.IsBackingElement"/>.</summary>
    internal static bool IsBackingNode(this WordEquation equation, OfficeXmlNode element) =>
        equation.IsBackingElement(element);

    /// <summary>
    /// The visible text and equation segments of <paramref name="container"/>; deleted revisions are included
    /// when <paramref name="includeDeletedRevisions"/> is set, for views that show tracked changes.
    /// </summary>
    internal static IReadOnlyList<WordEquationContentSegment> VisibleEquationContentSegments(OfficeXmlNode container,
        IReadOnlyList<WordEquationOccurrence> occurrences, Func<OfficeXmlNode, bool>? includeElement = null,
        bool includeDeletedRevisions = false) =>
        WordEquation.GetVisibleContentSegments(container, occurrences, includeElement, includeDeletedRevisions);

    /// <summary>The run artifact (break, note reference, ...) the equation segment stands for, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode ArtifactNode(this WordEquationContentSegment segment) => segment.ArtifactElement;

    /// <summary>The run object the equation segment's text comes from, or <paramref name="paragraph"/>.</summary>
    internal static WordParagraph CreateSourceParagraph(this WordEquationContentSegment segment, WordParagraph paragraph) =>
        segment.CreateSourceParagraph(paragraph._document, paragraph.ParagraphNode, paragraph);

    /// <summary>The run object the segment's text comes from in <paramref name="paragraph"/>, or <paramref name="fallback"/>.</summary>
    internal static WordParagraph CreateSourceParagraph(this WordEquationContentSegment segment, WordDocument document,
        OfficeXmlNode paragraph, WordParagraph fallback) =>
        segment.CreateSourceParagraph(document, paragraph, fallback);

    /// <summary>The item texts of a repeating-section content control.</summary>
    internal static IReadOnlyList<string> ReadRepeatingSectionItemTexts(OfficeXmlNode repeatingSection) =>
        WordRepeatingSection.ReadItemTexts(repeatingSection);

    /// <summary>The elements a block content control shows, as <see cref="WordDocumentTraversal.GetBlockContentElements"/> projects them.</summary>
    internal static IReadOnlyList<WordElement> GetBlockContentElements(WordDocument document, OfficeXmlNode block,
        Func<OfficeXmlNode, bool>? includeParagraph = null) =>
        WordDocumentTraversal.GetBlockContentElements(document, block, includeParagraph);

    // ---- Notes ----------------------------------------------------------------------------------------------------

    /// <summary>The ordinary footnote with this identifier, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode FindFootnoteNode(this WordDocument? document, long? referenceId) =>
        document == null ? default : WordNoteResolver.Find(document, "footnote", referenceId);

    /// <summary>The ordinary endnote with this identifier, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode FindEndnoteNode(this WordDocument? document, long? referenceId) =>
        document == null ? default : WordNoteResolver.Find(document, "endnote", referenceId);

    /// <summary>Whether a <c>w:footnote</c> or <c>w:endnote</c> is an ordinary note rather than a separator story.</summary>
    internal static bool IsOrdinaryNote(OfficeXmlNode note) =>
        WordNoteResolver.IsOrdinary(note);

    /// <summary>
    /// The detached default separator (or continuation separator) story Word uses when the part registers none: one
    /// single-spaced paragraph holding the mark. The package is not changed.
    /// </summary>
    internal static OfficeXmlNode CreateImplicitNoteSeparatorStory(bool endnote, bool continuation) {
        W.FootnoteEndnoteType story = endnote ? new W.Endnote() : new W.Footnote();
        story.Type = continuation ? W.FootnoteEndnoteValues.ContinuationSeparator : W.FootnoteEndnoteValues.Separator;
        story.Id = continuation ? 0 : -1;
        OpenXmlElement mark = continuation ? new W.ContinuationSeparatorMark() : new W.SeparatorMark();
        story.Append(new W.Paragraph(
            new W.ParagraphProperties(new W.SpacingBetweenLines { Line = "240", LineRule = W.LineSpacingRuleValues.Auto }),
            new W.Run(mark)));
        return Wrap(story);
    }

    // ---- Formatting -----------------------------------------------------------------------------------------------

    /// <summary>A <c>w:color</c> as an RGB hex value, theme references first; null when the element is missing.</summary>
    internal static string? ResolveColorHex(OfficeXmlNode color, WordDocument? document) =>
        WordRunFormatting.ResolveColorHex(color, document);

    /// <summary>A <c>w:shd</c> fill resolved against the document theme, as RGB hex, or null.</summary>
    internal static string? ResolveShadingFillColorHex(OfficeXmlNode shading, WordDocument document) =>
        WordRunFormatting.ResolveShadingFillColorHex(shading, document);

    /// <summary>A border's color resolved against the document theme, as RGB hex, or null.</summary>
    internal static string? ResolveBorderColorHex(OfficeXmlNode border, WordDocument document) =>
        WordRunFormatting.ResolveBorderColorHex(border, document);

    /// <summary>The shading of the nearest table cell holding the paragraph, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode ContainingTableCellShadingNode(this WordParagraph paragraph) =>
        WordRunFormatting.ResolveContainingTableCellShading(paragraph);

    /// <summary>The cell's resolved <c>w:shd</c>, as <see cref="WordRunFormatting.ResolveTableCellShading(WordTableCell)"/>.</summary>
    internal static OfficeXmlNode ResolveTableCellShading(WordTableCell cell) =>
        WordRunFormatting.ResolveTableCellShading(cell);

    /// <summary>The table's resolved <c>w:shd</c>, as <see cref="WordRunFormatting.ResolveTableShading(WordTable)"/>.</summary>
    internal static OfficeXmlNode ResolveTableShading(WordTable table) =>
        WordRunFormatting.ResolveTableShading(table);

    /// <summary>The highlight token of run properties, as <see cref="WordRunFormatting.ReadRunHighlight"/>.</summary>
    internal static string? ReadRunHighlight(OfficeXmlNode properties) =>
        WordRunFormatting.ReadRunHighlight(properties);

    /// <summary>The run's highlight token from its properties, styles, the table style and the document defaults.</summary>
    internal static string? ResolveRunHighlightToken(WordParagraph paragraph, string? tableStyleHighlight = null) =>
        WordRunFormatting.ResolveRunHighlight(paragraph, tableStyleHighlight);

    /// <summary>The RGB hex value of a highlight token; none and unknown tokens have no paint.</summary>
    internal static string? HighlightColorHexOfToken(string? highlight) =>
        WordRunFormatting.GetHighlightColorHex(highlight);

    /// <summary>A <c>w:tblHeader</c> flag as the table row reads it: a missing value is on, explicit off forms are off.</summary>
    internal static bool ReadTableHeaderOnOff(OfficeXmlNode tableHeader) =>
        WordTableRow.ReadOnOff(tableHeader);

    /// <summary>The resolved type token of a preferred table width, as <see cref="WordTableWidthNative.ResolveType"/>.</summary>
    internal static string? ResolveTableWidthType(OfficeXmlNode width) =>
        WordTableWidthNative.ResolveType(width);

    /// <summary>The resolved type token of a cell width, as <see cref="WordTableWidthNative.ResolveCellType"/>.</summary>
    internal static string? ResolveTableCellWidthType(OfficeXmlNode width) =>
        WordTableWidthNative.ResolveCellType(width);

    /// <summary>The table alignment token of a <c>w:jc</c> in table properties, as <see cref="WordTableAlignmentResolver.Read"/>.</summary>
    internal static string? ReadTableAlignment(OfficeXmlNode justification, bool rightToLeft) =>
        WordTableAlignmentResolver.Read(justification, rightToLeft)?.ToOpenXmlToken();

    /// <summary>Whether table properties lay the table out right to left, as <see cref="WordTableAlignmentResolver.IsRightToLeft"/>.</summary>
    internal static bool IsTableRightToLeft(OfficeXmlNode tableProperties) =>
        WordTableAlignmentResolver.IsRightToLeft(tableProperties);

    // ---- Drawings and packages ------------------------------------------------------------------------------------

    /// <summary>
    /// Reads a <c>w:drawing</c>'s placement and size, as <see cref="WordDrawingLayoutReader.TryRead(OfficeXmlNode, out WordDrawingLayoutInfo)"/>.
    /// A drawing inside markup the model doesn't read has none.
    /// </summary>
    internal static bool TryReadDrawingLayout(OfficeXmlNode drawing, out WordDrawingLayoutInfo layout) =>
        WordDrawingLayoutReader.TryRead(drawing.IsModelElement() ? drawing : default, out layout);

    /// <summary>The VML shape's style declarations, as <see cref="ImageShapeStyleHelper.GetStyle"/>.</summary>
    internal static Dictionary<string, string> VmlShapeStyle(OfficeXmlNode shape) => ImageShapeStyleHelper.GetStyle(shape.Attribute("style"));

    /// <summary>
    /// The <c>a:theme</c> root of the main document part of the package that holds <paramref name="element"/>, or
    /// <see cref="OfficeXmlNode.None"/> for a detached element or a package without a theme.
    /// </summary>
    internal static OfficeXmlNode PackageThemeNode(this OfficeXmlNode element) =>
        element.Tree != null
            ? WordPackageView.OwnedPartContaining(element)?.Package.Main?.FirstPart(WordPackageView.ThemeRelationshipType)?.RootNamed(WordXml.A, "theme") ?? default
            : PartOf(element)?.OpenXmlPackage is WordprocessingDocument document
            ? Wrap(document.MainDocumentPart?.ThemePart?.Theme)
            : default;

    /// <summary>The <c>w:hdr</c> roots of the header parts, then the <c>w:ftr</c> roots of the footer parts.</summary>
    internal static IReadOnlyList<OfficeXmlNode> HeaderFooterRootNodes(this WordDocument document) {
        if (OwnedModelOf(document) != null) return OwnedHeaderFooterRoots(document).Select(root => root.Root).ToList();
        var roots = new List<OfficeXmlNode>();
        MainDocumentPart? main = Main(document);
        if (main == null) return roots;
        foreach (HeaderPart part in main.HeaderParts) {
            if (part.Header is { } header) roots.Add(Wrap(header));
        }
        foreach (FooterPart part in main.FooterParts) {
            if (part.Footer is { } footer) roots.Add(Wrap(footer));
        }
        return roots;
    }

    /// <summary>
    /// The target of an external hyperlink relationship <paramref name="relationshipId"/> from the part that holds the
    /// paragraph, or null when it is missing or internal.
    /// </summary>
    internal static Uri? ExternalHyperlinkTarget(this WordParagraph paragraph, string? relationshipId) {
        if (paragraph.ParagraphNode.Tree != null) return OwnedExternalHyperlinkTarget(paragraph, relationshipId);
        HyperlinkRelationship? relationship = WordHyperLink.FindHyperlinkRelationship(
            WordHyperLink.ResolveRelationshipPart(paragraph._document, paragraph._paragraph), relationshipId);
        return relationship is { IsExternal: true } ? relationship.Uri : null;
    }

    /// <summary>Writes a copy of the document's package to <paramref name="destination"/>, unchanged and without saving.</summary>
    internal static void ClonePackage(this WordDocument document, Stream destination) {
        if (document._ownedModel is { } model) {
            model.Save(destination);
            return;
        }
        using (document._wordprocessingDocument.Clone(destination, true)) {
        }
    }

    internal static void ResolveParagraphInsertNodes(WordParagraph anchor, WordParagraph content,
        out OfficeXmlNode anchorNode, out OfficeXmlNode contentNode) {
        anchorNode = Wrap(anchor._paragraph);
        contentNode = Wrap(content._paragraph);
    }

    /// <summary>Whether a package read failed on a part relationship layout the package reader rejects.</summary>
    internal static bool IsPackageReadException(Exception exception) => exception is OpenXmlPackageException;

    // ---- Helpers --------------------------------------------------------------------------------------------------

    private static string? EnumToken<T>(T? value) where T : struct, IEnumValue => value.HasValue ? value.Value.Value : null;

    private static List<OfficeXmlNode> ToNodes(IReadOnlyList<OpenXmlElement> elements) {
        var nodes = new List<OfficeXmlNode>(elements.Count);
        foreach (OpenXmlElement element in elements) nodes.Add(Wrap(element));
        return nodes;
    }

    private static List<OpenXmlElement> ToElements(IReadOnlyList<OfficeXmlNode> nodes) {
        var elements = new List<OpenXmlElement>(nodes.Count);
        foreach (OfficeXmlNode node in nodes) elements.Add((OpenXmlElement)node.SdkElement!);
        return elements;
    }

    // ---- Word.Html (read) ---

    /// <summary>
    /// A style and its ancestors of the <c>w:type</c> token <paramref name="type"/> (<c>paragraph</c>, <c>character</c>,
    /// <c>table</c>, <c>numbering</c>), as <see cref="WordStyleCatalog.EnumerateChain"/> reads them.
    /// </summary>
    internal static IEnumerable<OfficeXmlNode> StyleChainNodes(this WordStyleCatalog catalog, string? styleId, string type) {
        foreach (OfficeXmlNode style in catalog.EnumerateChainNodes(styleId, StyleType(type))) yield return style;
    }

    private static W.StyleValues StyleType(string type) => type switch {
        "paragraph" => W.StyleValues.Paragraph,
        "character" => W.StyleValues.Character,
        "table" => W.StyleValues.Table,
        "numbering" => W.StyleValues.Numbering,
        _ => new W.StyleValues(type)
    };

    /// <summary>The first <c>w:style</c> with this identifier, as <see cref="WordStyleCatalog.FindById"/>.</summary>
    internal static OfficeXmlNode FindStyleNodeById(this WordStyleCatalog catalog, string? styleId) =>
        catalog.FindNodeById(styleId);

    /// <summary>Whether the table's look turns first-row formatting on, as <see cref="WordTable.HasFirstRowFormatting"/>.</summary>
    internal static bool HasFirstRowFormatting(OfficeXmlNode table) => WordTable.HasFirstRowFormatting(table);

    /// <summary>The check box's <c>w:sdt</c>.</summary>
    internal static OfficeXmlNode SdtRunNode(this WordCheckBox checkBox) => checkBox.Node;

    /// <summary>The drop-down list's <c>w:sdt</c>.</summary>
    internal static OfficeXmlNode SdtRunNode(this WordDropDownList dropDownList) => dropDownList.Node;

    /// <summary>The combo box's <c>w:sdt</c>.</summary>
    internal static OfficeXmlNode SdtRunNode(this WordComboBox comboBox) => comboBox.Node;

    /// <summary>The date picker's <c>w:sdt</c>.</summary>
    internal static OfficeXmlNode SdtRunNode(this WordDatePicker datePicker) => datePicker.Node;

    /// <summary>The content control's inline or block <c>w:sdt</c>, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode SdtElementNode(this WordStructuredDocumentTag tag) => tag.Node;

    /// <summary>The cell's resolved border on <paramref name="side"/>, as <see cref="WordRunFormatting.ResolveTableCellBorder(WordTableCell, WordTableBorderSide)"/>.</summary>
    internal static OfficeXmlNode ResolveTableCellBorderNode(WordTableCell cell, WordTableBorderSide side) =>
        WordRunFormatting.ResolveTableCellBorder(cell, side);

    /// <summary>The cell's resolved diagonal border, as <see cref="WordRunFormatting.ResolveTableCellDiagonalBorder"/>.</summary>
    internal static OfficeXmlNode ResolveTableCellDiagonalBorderNode(WordTableCell cell, bool descending) =>
        WordRunFormatting.ResolveTableCellDiagonalBorder(cell, descending);

    /// <summary>The footnote a <c>w:footnoteReference</c> in <paramref name="run"/>'s paragraph names, read from a detached run holding a copy of the reference.</summary>
    internal static WordFootNote FootNoteForReference(this WordParagraph run, OfficeXmlNode footnoteReference) {
        OfficeXmlNode copy = run.ParagraphNode.CreateElement(OpenXml.WordXml.W, "r");
        return new WordFootNote(run._document, run.ParagraphNode, copy, copy.Append(footnoteReference.Clone()));
    }

    /// <summary>The endnote a <c>w:endnoteReference</c> in <paramref name="run"/>'s paragraph names, read from a detached run holding a copy of the reference.</summary>
    internal static WordEndNote EndNoteForReference(this WordParagraph run, OfficeXmlNode endnoteReference) {
        OfficeXmlNode copy = run.ParagraphNode.CreateElement(OpenXml.WordXml.W, "r");
        return new WordEndNote(run._document, run.ParagraphNode, copy, copy.Append(endnoteReference.Clone()));
    }

    /// <summary>
    /// The part roots the HTML export inspects, in the order it reads them: custom properties (when asked), the field
    /// roots (body, headers, footers, notes, comments), chart parts of the stories and the charts they hold, comments,
    /// styles, numbering, theme, font table, settings and web settings. A styles part the streaming reader can count
    /// without loading has no root and carries its element count instead.
    /// </summary>
    internal static IEnumerable<(OfficeXmlNode Root, string PartUri, long StreamedElements)> HtmlExportRoots(
        this WordDocument document, bool includeCustomProperties) {
        if (OwnedModelOf(document) is { } model) {
            foreach (var owned in OwnedHtmlExportRoots(document, model, includeCustomProperties)) yield return owned;
            yield break;
        }
        MainDocumentPart? mainPart = Main(document);
        if (mainPart == null) yield break;
        CustomFilePropertiesPart? customPropertiesPart = includeCustomProperties ? document._wordprocessingDocument.CustomFilePropertiesPart : null;
        if (customPropertiesPart?.Properties is OpenXmlElement customProperties) {
            yield return (Wrap(customProperties), customPropertiesPart.Uri.ToString(), 0);
        }

        foreach (WordFieldInventory.FieldRoot root in WordFieldInventory.EnumerateFieldRoots(mainPart)) {
            yield return (Wrap(root.Root), root.PartUri, 0);
        }
        var chartUris = new HashSet<Uri>();
        IEnumerable<OpenXmlPart> stories = new OpenXmlPart[] { mainPart }
            .Concat(mainPart.HeaderParts).Concat(mainPart.FooterParts);
        if (mainPart.FootnotesPart != null) stories = stories.Append(mainPart.FootnotesPart);
        if (mainPart.EndnotesPart != null) stories = stories.Append(mainPart.EndnotesPart);
        foreach (var story in stories) {
            foreach (var chart in story.Parts.Select(relationship => relationship.OpenXmlPart)
                .Where(part => part.ContentType.IndexOf("chart", StringComparison.OrdinalIgnoreCase) >= 0)) {
                if (chartUris.Add(chart.Uri) && chart.RootElement is OpenXmlElement chartRoot)
                    yield return (Wrap(chartRoot), chart.Uri.ToString(), 0);
                foreach (var presentation in chart.Parts.Select(relationship => relationship.OpenXmlPart)
                    .Where(part => part.ContentType.IndexOf("chart", StringComparison.OrdinalIgnoreCase) >= 0)) {
                    if (chartUris.Add(presentation.Uri) && presentation.RootElement is OpenXmlElement presentationRoot)
                        yield return (Wrap(presentationRoot), presentation.Uri.ToString(), 0);
                }
            }
        }
        if (mainPart.WordprocessingCommentsPart?.Comments is OpenXmlElement comments) {
            yield return (Wrap(comments), mainPart.WordprocessingCommentsPart.Uri.ToString(), 0);
        }
        foreach (StylesPart? stylesPart in new StylesPart?[] { mainPart.StyleDefinitionsPart, mainPart.StylesWithEffectsPart }) {
            if (stylesPart == null) continue;
            if (WordStyleDefinitionsReader.TryCountElements(stylesPart) is long count) {
                yield return (default, stylesPart.Uri.ToString(), count);
            } else if (stylesPart.Styles is OpenXmlElement styles) {
                yield return (Wrap(styles), stylesPart.Uri.ToString(), 0);
            }
        }
        if (mainPart.NumberingDefinitionsPart?.Numbering is OpenXmlElement numbering) {
            yield return (Wrap(numbering), mainPart.NumberingDefinitionsPart.Uri.ToString(), 0);
        }
        if (mainPart.ThemePart?.Theme is OpenXmlElement theme) {
            yield return (Wrap(theme), mainPart.ThemePart.Uri.ToString(), 0);
        }
        if (mainPart.FontTablePart?.Fonts is OpenXmlElement fonts) {
            yield return (Wrap(fonts), mainPart.FontTablePart.Uri.ToString(), 0);
        }
        if (mainPart.DocumentSettingsPart?.Settings is OpenXmlElement settings) {
            yield return (Wrap(settings), mainPart.DocumentSettingsPart.Uri.ToString(), 0);
        }
        if (mainPart.WebSettingsPart?.WebSettings is OpenXmlElement webSettings) {
            yield return (Wrap(webSettings), mainPart.WebSettingsPart.Uri.ToString(), 0);
        }
    }

    /// <summary>The text of an element the SDK reads as a leaf text element (<c>w:t</c>, <c>w:instrText</c>, <c>m:t</c>, ...), or null for any other element.</summary>
    internal static string? LeafText(this OfficeXmlNode element) => element.Tree != null
        ? IsOwnedLeafText(element) ? element.InnerText : null
        : element.SdkElement is OpenXmlLeafTextElement text ? text.Text : null;

    /// <summary>Whether the package holds a digital signature origin part.</summary>
    internal static bool HasDigitalSignatureOriginPart(this WordDocument document) => OwnedModelOf(document) != null
        ? WordPackageView.For(document).OwnedPackage.GetRelatedPartName(null, WordPackageModel.DigitalSignatureOriginRelationshipType) is { } origin &&
            WordPackageView.For(document).OwnedPackage.PartExists(origin)
        : document._wordprocessingDocument.DigitalSignatureOriginPart != null;

    /// <summary>Puts <paramref name="body"/> in place of the document's <c>w:body</c>.</summary>
    internal static void SetBodyNode(this WordDocument document, OfficeXmlNode body) => document._document.Body = (W.Body)body.SdkElement!;

    /// <summary>
    /// Makes <paramref name="replacement"/> the root of the part <paramref name="currentRoot"/> (a <c>w:hdr</c>,
    /// <c>w:ftr</c>, <c>w:footnotes</c>, <c>w:endnotes</c> or <c>w:comments</c>) belongs to. False when it belongs to none.
    /// </summary>
    internal static bool ReplacePartRootNode(OfficeXmlNode currentRoot, OfficeXmlNode replacement) {
        switch (currentRoot.SdkElement) {
            case W.Header { HeaderPart: { } part }: part.Header = (W.Header)replacement.SdkElement!; return true;
            case W.Footer { FooterPart: { } part }: part.Footer = (W.Footer)replacement.SdkElement!; return true;
            case W.Footnotes { FootnotesPart: { } part }: part.Footnotes = (W.Footnotes)replacement.SdkElement!; return true;
            case W.Endnotes { EndnotesPart: { } part }: part.Endnotes = (W.Endnotes)replacement.SdkElement!; return true;
            case W.Comments { WordprocessingCommentsPart: { } part }: part.Comments = (W.Comments)replacement.SdkElement!; return true;
            default: return false;
        }
    }

    /// <summary>Makes the header or footer object read <paramref name="root"/> (a <c>w:hdr</c> or <c>w:ftr</c>).</summary>
    internal static void SetRootNode(this WordHeaderFooter headerFooter, OfficeXmlNode root) {
        if (root.SdkElement is W.Header header) headerFooter._header = header;
        else headerFooter._footer = (W.Footer)root.SdkElement!;
    }

    /// <summary>
    /// The identifier the main document part gives the header part (<paramref name="header"/>) or footer part of the
    /// story, or null when the story has no such part or the main part doesn't reference it.
    /// </summary>
    internal static string? MainPartRelationshipId(this WordHeaderFooter story, bool header) {
        MainDocumentPart? main = Main(story.Document);
        OpenXmlPart? part = header ? story._header?.HeaderPart : story._footer?.FooterPart;
        if (main == null || part == null || !main.Parts.Any(relationship => ReferenceEquals(relationship.OpenXmlPart, part))) return null;
        return main.GetIdOfPart(part);
    }

    /// <summary>The run properties the run's formatting reads, its content control's included, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal static OfficeXmlNode ScopedRunPropertiesNode(this WordParagraph run) => run.DirectRunPropertiesNode;

    /// <summary>Whether the <c>w:drawing</c> holds a chart, as <see cref="WordParagraph.DrawingOwnsChart"/>.</summary>
    internal static bool DrawingOwnsChart(OfficeXmlNode drawing) => WordParagraph.DrawingNodeOwnsChart(drawing);

    /// <summary>A chart object over the chart <c>w:drawing</c> <paramref name="drawing"/> in <paramref name="run"/>.</summary>
    internal static WordChart ChartView(WordParagraph run, OfficeXmlNode drawing) =>
        new(run._document, run, drawing);

    /// <summary>An image object over the picture <c>w:drawing</c> <paramref name="drawing"/>.</summary>
    internal static WordImage ImageView(this WordDocument document, OfficeXmlNode drawing) =>
        new(WordParagraph.Wrap(document, drawing.AncestorOrSelf(WordXml.W, "p"), drawing.AncestorOrSelf(WordXml.W, "r")), drawing);

    /// <summary>An image object over the VML <c>v:shape</c> <paramref name="shape"/> in <paramref name="run"/>.</summary>
    internal static WordImage VmlImageView(WordParagraph run, OfficeXmlNode shape) =>
        new(run, shape);

    /// <summary>Whether the paragraph child carries visible equation content, as <see cref="WordEquation.IsVisibleEquationContentContainer"/>.</summary>
    internal static bool IsVisibleEquationContentContainer(OfficeXmlNode element) =>
        WordEquation.IsVisibleEquationContentContainer(element);

    /// <summary>The direct child of <paramref name="paragraph"/> that holds <paramref name="element"/>, as <see cref="WordEquation.GetDirectChild"/>.</summary>
    internal static OfficeXmlNode GetDirectParagraphChild(OfficeXmlNode paragraph, OfficeXmlNode element) =>
        WordEquation.GetDirectChild(paragraph, element);

    /// <summary>The hyperlink's <c>w:hyperlink</c>.</summary>
    internal static OfficeXmlNode Node(this WordHyperLink hyperlink) => hyperlink.ElementNode;

    // ---- Word.Html (build) ---

    private static readonly ConditionalWeakTable<OfficeXmlTree, Dictionary<int, List<object>>> OwnedAnnotations = new();

    /// <summary>Attaches an in-memory annotation object to the element; it isn't written to the document.</summary>
    internal static void AddAnnotation(this OfficeXmlNode element, object annotation) {
        if (element.Tree is not { } tree) {
            ((OpenXmlElement)element.SdkElement!).AddAnnotation(annotation);
            return;
        }
        Dictionary<int, List<object>> annotations = OwnedAnnotations.GetOrCreateValue(tree);
        if (!annotations.TryGetValue(element.Node, out List<object>? nodeAnnotations)) {
            nodeAnnotations = new List<object>();
            annotations.Add(element.Node, nodeAnnotations);
        }
        nodeAnnotations.Add(annotation);
    }

    /// <summary>The element's first annotation of type <typeparamref name="T"/>, or null.</summary>
    internal static T? Annotation<T>(this OfficeXmlNode element) where T : class => element.Tree is { } tree
        ? OwnedAnnotations.TryGetValue(tree, out var annotations) && annotations.TryGetValue(element.Node, out var nodeAnnotations)
            ? nodeAnnotations.OfType<T>().FirstOrDefault() : null
        : (element.SdkElement as OpenXmlElement)?.Annotation<T>();

    /// <summary>Removes the element's annotations of type <typeparamref name="T"/>.</summary>
    internal static void RemoveAnnotations<T>(this OfficeXmlNode element) where T : class {
        if (element.Tree is not { } tree) {
            (element.SdkElement as OpenXmlElement)?.RemoveAnnotations<T>();
        } else if (OwnedAnnotations.TryGetValue(tree, out var annotations) && annotations.TryGetValue(element.Node, out var nodeAnnotations)) {
            nodeAnnotations.RemoveAll(annotation => annotation is T);
            if (nodeAnnotations.Count == 0) annotations.Remove(element.Node);
        }
    }

    /// <summary>The Word elements for generated block elements (paragraphs, tables, content controls), in order.</summary>
    internal static IReadOnlyList<WordElement> WrapBlockElements(WordDocument document, IEnumerable<OfficeXmlNode> blocks,
        CancellationToken cancellationToken = default) =>
        WordSection.WrapBlockElements(document, blocks, cancellationToken);

    /// <summary>The last body block and last paragraph of the section, when the body layout matches it cheaply.</summary>
    internal static bool TryGetLastBlockNodes(this WordSection section, out OfficeXmlNode lastBlock, out OfficeXmlNode lastParagraph) =>
        section.TryGetLastBodyBlocks(out lastBlock, out lastParagraph);

    /// <summary>
    /// The body paragraphs after <paramref name="lastParagraph"/> and tables after <paramref name="lastBlock"/> in the
    /// section, as <see cref="WordSection.TryGetBodyBlocksAfter"/> collects them.
    /// </summary>
    internal static bool TryGetBlockNodesAfter(this WordSection section, OfficeXmlNode lastBlock, OfficeXmlNode lastParagraph,
        List<OfficeXmlNode> paragraphs, List<OfficeXmlNode> tables) =>
        section.TryGetBodyBlocksAfter(lastBlock, lastParagraph, paragraphs, tables);


    /// <summary>The usable content width of a <c>w:tc</c> in twips, or null when it can't be estimated.</summary>
    internal static int? EstimateCellContentWidthInDxa(WordDocument document, OfficeXmlNode cell) =>
        WordTable.EstimateCellContentWidthInDxa(document, cell);

    /// <summary>
    /// A cell-width estimator for one <c>w:tbl</c>: given a <c>w:tc</c>, its grid column and its span, the usable content
    /// width in twips.
    /// </summary>
    internal static Func<OfficeXmlNode, int, int, int?> CreateCellContentWidthEstimatorInDxa(WordDocument document, OfficeXmlNode table) =>
        WordTable.CreateCellContentWidthEstimatorInDxa(document, table);

    /// <summary>Adds an internal hyperlink to <paramref name="anchor"/> holding <paramref name="inlineContent"/>.</summary>
    internal static WordParagraph AddHyperLinkContent(WordParagraph paragraph, IEnumerable<OfficeXmlNode> inlineContent, string anchor,
        bool addStyle = false, string tooltip = "", bool history = true, bool moveContent = false) =>
        WordHyperLink.AddHyperLinkContent(paragraph, inlineContent, anchor,
            addStyle, tooltip, history, moveContent);

    /// <summary>Adds an external hyperlink to <paramref name="uri"/> holding <paramref name="inlineContent"/>.</summary>
    internal static WordParagraph AddHyperLinkContent(WordParagraph paragraph, IEnumerable<OfficeXmlNode> inlineContent, Uri uri,
        bool addStyle = false, string tooltip = "", bool history = true, bool moveContent = false) =>
        WordHyperLink.AddHyperLinkContent(paragraph, inlineContent, uri,
            addStyle, tooltip, history, moveContent);

    /// <summary>The story root (document, header, footer, notes or comments) that holds the paragraph.</summary>
    internal static OfficeXmlNode LocationNode(this WordParagraph paragraph) => paragraph.StoryLocationNode();

    /// <summary>The <c>wp:positionH</c> of an anchored image; throws for an inline image, as the model does.</summary>
    internal static OfficeXmlNode HorizontalPositionNode(this WordImage image) => image.PositionNode(horizontal: true, required: true);

    // ---- Word.Markdown ---

    /// <summary>
    /// The identifier of the first default style of the <c>w:type</c> token <paramref name="type"/>, as
    /// <see cref="WordStyleCatalog.DefaultStyleId"/> reads it.
    /// </summary>
    internal static string? DefaultStyleId(this WordStyleCatalog catalog, string type) => catalog.DefaultStyleId(StyleType(type));

    /// <summary>
    /// A detached <c>w:style</c> holding the theme's table body or header text defaults, as
    /// <see cref="WordThemeDefaults.CreateTableTextStyle(OfficeXmlNode, OfficeTheme, bool)"/> builds it.
    /// </summary>
    internal static OfficeXmlNode CreateTableTextStyleNode(OfficeTheme theme, bool header) =>
        WordThemeDefaults.CreateTableTextStyle(OfficeXmlNode.None.CreateElement(Word.OpenXml.WordXml.W, "styles"), theme, header);

    /// <summary>Whether the <c>w:tc</c> takes the theme's header text, as <see cref="WordDocument.IsThemeHeaderCell"/>.</summary>
    internal static bool IsThemeHeaderCell(OfficeXmlNode cell, WordParagraph paragraph) => WordDocument.IsThemeHeaderCell(cell, paragraph._document.GetStyleDefinitionsRoot());

    /// <summary>
    /// Replaces the children of <paramref name="target"/> named as <paramref name="value"/> with a copy of it, in schema
    /// order, as <see cref="WordThemeDefaults.SetVisualChild"/>.
    /// </summary>
    internal static void SetVisualChild(OfficeXmlNode target, OfficeXmlNode value) =>
        WordThemeDefaults.SetVisualChild(target, value, WRPrView.Order);

    // ---- Word.Rtf ---

    /// <summary>The EQ field instruction for an Office Math element, as <see cref="WordMath.ToEquationFieldInstruction"/>.</summary>
    internal static string MathEquationFieldInstruction(OfficeXmlNode element) =>
        WordMath.ToEquationFieldInstruction(element);

    /// <summary>The footnote the <c>w:footnoteReference</c> <paramref name="footnoteReference"/> in this run names.</summary>
    internal static WordFootNote FootNoteView(this WordParagraph run, OfficeXmlNode footnoteReference) =>
        new(run._document, run.ParagraphNode, run.InlineRunNode, footnoteReference);

    /// <summary>The endnote the <c>w:endnoteReference</c> <paramref name="endnoteReference"/> in this run names.</summary>
    internal static WordEndNote EndNoteView(this WordParagraph run, OfficeXmlNode endnoteReference) =>
        new(run._document, run.ParagraphNode, run.InlineRunNode, endnoteReference);

    /// <summary>A comment holding the detached <c>w:p</c> elements <paramref name="paragraphs"/>, as <c>WordComment.Create</c> adds it.</summary>
    internal static WordComment CreateComment(WordDocument document, string author, string initials, IReadOnlyList<OfficeXmlNode> paragraphs) =>
        WordComment.Create(document, author, initials, paragraphs);

    /// <summary>A <c>w:shd</c> pattern color resolved against the document theme, as RGB hex, or null.</summary>
    internal static string? ResolveShadingForegroundColorHex(OfficeXmlNode shading, WordDocument document) =>
        WordRunFormatting.ResolveShadingForegroundColorHex(shading, document);

    /// <summary>The native type token of a preferred width, as <see cref="WordTableWidthNative.NativeType"/>.</summary>
    internal static string? NativeTableWidthType(OfficeXmlNode width) =>
        WordTableWidthNative.NativeType(width);

    /// <summary>The numeric value of a preferred width, as <see cref="WordTableWidthNative.NumericValue"/>.</summary>
    internal static int? TableWidthNumericValue(OfficeXmlNode width) =>
        WordTableWidthNative.NumericValue(width);

    /// <summary>A preferred width read as <see cref="WordTableWidthNative.Read"/> reads it, or null.</summary>
    internal static WordTableWidth? ReadTableWidth(OfficeXmlNode width) =>
        WordTableWidthNative.Read(width);

    /// <summary>
    /// The <c>w:hdr</c> roots of the header parts, then the <c>w:ftr</c> roots of the footer parts, each with the
    /// identifier the main document part gives its part.
    /// </summary>
    internal static IReadOnlyList<(OfficeXmlNode Root, string RelationshipId)> HeaderFooterRootsWithRelationshipIds(this WordDocument document) {
        if (OwnedModelOf(document) != null) return OwnedHeaderFooterRoots(document);
        var roots = new List<(OfficeXmlNode, string)>();
        MainDocumentPart? main = Main(document);
        if (main == null) return roots;
        foreach (HeaderPart part in main.HeaderParts) {
            if (part.Header is { } header) roots.Add((Wrap(header), main.GetIdOfPart(part)));
        }
        foreach (FooterPart part in main.FooterParts) {
            if (part.Footer is { } footer) roots.Add((Wrap(footer), main.GetIdOfPart(part)));
        }
        return roots;
    }

    /// <summary>Adds the section's header of this type, as <see cref="WordHeadersAndFooters.AddHeaderReference"/>.</summary>
    internal static void AddHeaderReference(WordDocument document, WordSection section, WordHeaderFooterType type) =>
        WordHeadersAndFooters.AddHeaderReference(document, section, type.ToOpenXml());

    /// <summary>Adds the section's footer of this type, as <see cref="WordHeadersAndFooters.AddFooterReference"/>.</summary>
    internal static void AddFooterReference(WordDocument document, WordSection section, WordHeaderFooterType type) =>
        WordHeadersAndFooters.AddFooterReference(document, section, type.ToOpenXml());

    /// <summary>The <c>w:styles</c> root, adding the styles part or an empty root when missing; None without a main part.</summary>
    internal static OfficeXmlNode GetOrAddStylesNode(this WordDocument document) {
        if (OwnedModelOf(document) != null && document.StylesNode() is { Exists: true } owned) return owned;
        MainDocumentPart? main = Main(document);
        if (main == null) return default;
        StyleDefinitionsPart part = main.StyleDefinitionsPart ?? main.AddNewPart<StyleDefinitionsPart>();
        part.Styles ??= new W.Styles();
        return Wrap(part.Styles);
    }

    /// <summary>A new, detached, empty <c>w:numbering</c> root.</summary>
    internal static OfficeXmlNode CreateDetachedNumbering() => Wrap(new W.Numbering());

    /// <summary>
    /// Makes the <c>w:numbering</c> <paramref name="numbering"/> the root of the numbering part, adding the part when
    /// missing; a root that is already the part's stays as it is.
    /// </summary>
    internal static void SetNumberingNode(this WordDocument document, OfficeXmlNode numbering) {
        MainDocumentPart main = Main(document)!;
        NumberingDefinitionsPart part = main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>();
        if (!ReferenceEquals(part.Numbering, numbering.SdkElement)) part.Numbering = (W.Numbering)numbering.SdkElement!;
    }
}
