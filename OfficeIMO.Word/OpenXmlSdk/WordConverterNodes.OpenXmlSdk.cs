using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Word;

// The converter node API over a document the SDK package holds. Every member here is the SDK branch of a member in
// Converters/WordConverterNodes.cs, or an SDK-only helper the engine calls on SDK elements; it goes with the SDK package.
internal static partial class WordConverterNodes {
    // Every adapter wraps the model's SDK element through Wrap. Once the engine holds an element as an OfficeXmlNode,
    // the overload below turns the old wrapping call into a build error, instead of a node boxed as an SDK element.
    private static OfficeXmlNode Wrap(object? sdkElement) => OfficeXmlNode.FromSdk(sdkElement);

    [Obsolete("The model already holds this element as an OfficeXmlNode: return it instead of wrapping it.", error: true)]
    private static OfficeXmlNode Wrap(OfficeXmlNode node) => node;

    private static MainDocumentPart? Main(WordDocument? document) => document?._wordprocessingDocument?.MainDocumentPart;

    // ---- Document parts -------------------------------------------------------------------------------------------

    private static OfficeXmlNode SdkDocumentNode(WordDocument document) => Wrap(document._document);
    private static OfficeXmlNode SdkBodyNode(WordDocument document) => Wrap(document._document?.Body);
    private static OfficeXmlNode SdkMainBodyNode(WordDocument document) => Wrap(document.TryGetBodyRoot());
    private static OfficeXmlNode SdkSettingsNode(WordDocument? document) => Wrap(Main(document)?.DocumentSettingsPart?.Settings);
    private static OfficeXmlNode SdkStylesNode(WordDocument? document) => Wrap(Main(document)?.StyleDefinitionsPart?.Styles);
    private static bool SdkHasStylesPart(WordDocument? document) => Main(document)?.StyleDefinitionsPart != null;
    private static OfficeXmlNode SdkNumberingNode(WordDocument? document) => Wrap(Main(document)?.NumberingDefinitionsPart?.Numbering);
    private static OfficeXmlNode SdkFootnotesNode(WordDocument? document) => Wrap(Main(document)?.FootnotesPart?.Footnotes);
    private static OfficeXmlNode SdkEndnotesNode(WordDocument? document) => Wrap(Main(document)?.EndnotesPart?.Endnotes);
    private static OfficeXmlNode SdkCommentsNode(WordDocument? document) => Wrap(Main(document)?.WordprocessingCommentsPart?.Comments);
    private static OfficeXmlNode SdkFontTableNode(WordDocument? document) => Wrap(Main(document)?.FontTablePart?.Fonts);
    private static OfficeXmlNode SdkThemeNode(WordDocument? document) => Wrap(Main(document)?.ThemePart?.Theme);

    // ---- Parts and relationships ----------------------------------------------------------------------------------

    private static OfficeXmlNode SdkPartRoot(OfficeXmlNode element) => Wrap(PartOf(element)?.RootElement);

    private static OfficeXmlNode SdkRelatedPartRoot(OfficeXmlNode element, string? relationshipId) =>
        Wrap(RelatedPart(element, relationshipId)?.RootElement);

    private static OfficeXmlNode SdkRelatedPartRoot(WordDocument document, string? relationshipId) =>
        Wrap(TryGetPart(Main(document), relationshipId)?.RootElement);

    private static bool SdkTryGetRelatedImagePartBytes(OfficeXmlNode element, string? relationshipId, long maxBytes, out byte[]? bytes) {
        bytes = null;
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

    private static OfficeXmlNode SdkPackageThemeNode(OfficeXmlNode element) =>
        PartOf(element)?.OpenXmlPackage is WordprocessingDocument document
            ? Wrap(document.MainDocumentPart?.ThemePart?.Theme)
            : default;

    private static List<(OfficeXmlNode Root, string RelationshipId)> SdkHeaderFooterRootsWithRelationshipIds(WordDocument document) {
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

    private static Uri? SdkExternalHyperlinkTarget(WordParagraph paragraph, string? relationshipId) {
        HyperlinkRelationship? relationship = WordHyperLink.FindHyperlinkRelationship(
            WordHyperLink.ResolveRelationshipPart(paragraph._document, paragraph._paragraph), relationshipId);
        return relationship is { IsExternal: true } ? relationship.Uri : null;
    }

    private static void SdkClonePackage(WordDocument document, Stream destination) {
        using (document._wordprocessingDocument.Clone(destination, true)) {
        }
    }

    private static bool SdkHasDigitalSignatureOriginPart(WordDocument document) =>
        document._wordprocessingDocument.DigitalSignatureOriginPart != null;

    private static string? SdkMainPartRelationshipId(WordHeaderFooter story, bool header) {
        MainDocumentPart? main = Main(story.Document);
        OpenXmlPart? part = header ? story._header?.HeaderPart : story._footer?.FooterPart;
        if (main == null || part == null || !main.Parts.Any(relationship => ReferenceEquals(relationship.OpenXmlPart, part))) return null;
        return main.GetIdOfPart(part);
    }

    private static IEnumerable<(OfficeXmlNode Root, string PartUri, long StreamedElements)> SdkHtmlExportRoots(
        WordDocument document, bool includeCustomProperties) {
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

    private static OfficeXmlNode SdkGetOrAddStylesNode(WordDocument document) {
        MainDocumentPart? main = Main(document);
        if (main == null) return default;
        StyleDefinitionsPart part = main.StyleDefinitionsPart ?? main.AddNewPart<StyleDefinitionsPart>();
        part.Styles ??= new W.Styles();
        return Wrap(part.Styles);
    }

    private static void SdkSetNumberingNode(WordDocument document, OfficeXmlNode numbering) {
        MainDocumentPart main = Main(document)!;
        NumberingDefinitionsPart part = main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>();
        if (numbering.Tree == null) {
            if (!ReferenceEquals(part.Numbering, numbering.SdkElement)) part.Numbering = (W.Numbering)numbering.SdkElement!;
            return;
        }
        // A numbering built in OfficeIMO's own tree becomes the content of a new typed root.
        part.Numbering = new W.Numbering();
        OfficeXmlNode root = Wrap(part.Numbering);
        for (OfficeXmlNode child = numbering.FirstChild; !child.IsNone; child = child.NextSibling) root.Append(child);
    }

    // ---- Model views over nodes -----------------------------------------------------------------------------------

    private static bool SdkIsModelElement(OfficeXmlNode element) => element.SdkElement is not OpenXmlUnknownElement;

    private static WordParagraph SdkParagraphView(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode bookmarkStart) {
        WordParagraph view = WordParagraph.Wrap(document, paragraph);
        if (bookmarkStart.SdkElement is W.BookmarkStart start) view._bookmarkStart = start;
        return view;
    }

    private static WordParagraph SdkRunView(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode run,
        OfficeXmlNode hyperlink, OfficeXmlNode visibleRun, IReadOnlyList<OfficeXmlNode>? visibleRunSourceChildren) =>
        new(document, (W.Paragraph)paragraph.SdkElement!, (W.Run)run.SdkElement!) {
            _hyperlink = (W.Hyperlink?)hyperlink.SdkElement,
            VisibleRunNode = visibleRun,
            VisibleRunSourceChildren = visibleRunSourceChildren
        };

    private static WordParagraph SdkSdtRunView(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode sdtRun) =>
        new(document, (W.Paragraph)paragraph.SdkElement!, (W.SdtRun)sdtRun.SdkElement!);

    private static WordParagraph SdkParagraphMarkRunView(WordParagraph paragraph) {
        var properties = new W.RunProperties();
        W.ParagraphMarkRunProperties? mark = paragraph._paragraph.ParagraphProperties?.ParagraphMarkRunProperties;
        if (mark != null) {
            foreach (OpenXmlElement property in mark.ChildElements) properties.Append(property.CloneNode(true));
        }
        return new WordParagraph(paragraph._document, paragraph._paragraph, new W.Run(properties));
    }

    private static List<WordParagraph> SdkConvertParagraphNodeToWordParagraphs(WordDocument document, OfficeXmlNode paragraph,
        CancellationToken cancellationToken) =>
        WordSection.ConvertParagraphToWordParagraphs(document, (W.Paragraph)paragraph.SdkElement!, cancellationToken: cancellationToken);

    private static OfficeXmlNode SdkCloneShallow(OfficeXmlNode element) => Wrap(((OpenXmlElement)element.SdkElement!).CloneNode(false));

    private static IDisposable SdkUseDetachedOwner(OfficeXmlNode root, WordDocument document, OfficeXmlNode source) =>
        WordPartOwnership.UseDetachedOwner((OpenXmlElement)root.SdkElement!,
            WordPartOwnership.Resolve(document, (OpenXmlElement)source.SdkElement!));

    private static List<OfficeXmlNode> SdkChildNodesIncludingMarkup(OfficeXmlNode element) =>
        ((OpenXmlElement)element.SdkElement!).ChildElements.Select(child => Wrap(child)).ToList();

    private static OfficeXmlNode SdkFirstChildIncludingMarkup(OfficeXmlNode element) => Wrap(((OpenXmlElement)element.SdkElement!).FirstChild);

    private static OfficeXmlNode SdkNextSiblingIncludingMarkup(OfficeXmlNode element) => Wrap(((OpenXmlElement)element.SdkElement!).NextSibling());

    private static string? SdkCodeRunChildText(OfficeXmlNode child) => child.SdkElement switch {
        W.Text text => text.Text,
        W.TabChar => "\t",
        W.Break lineBreak when lineBreak.Type == null || lineBreak.Type.Value == W.BreakValues.TextWrapping => "\n",
        W.CarriageReturn => "\n",
        _ => null
    };

    private static bool SdkIsInlineContentControl(OfficeXmlNode element) => element.SdkElement is W.SdtRun;

    private static bool SdkIsBlockContentControl(OfficeXmlNode element) => element.SdkElement is W.SdtBlock;

    private static string? SdkLeafText(OfficeXmlNode element) => element.SdkElement is OpenXmlLeafTextElement text ? text.Text : null;

    private static void SdkAddAnnotation(OfficeXmlNode element, object annotation) =>
        ((OpenXmlElement)element.SdkElement!).AddAnnotation(annotation);

    private static T? SdkAnnotation<T>(OfficeXmlNode element) where T : class => (element.SdkElement as OpenXmlElement)?.Annotation<T>();

    private static void SdkRemoveAnnotations<T>(OfficeXmlNode element) where T : class =>
        (element.SdkElement as OpenXmlElement)?.RemoveAnnotations<T>();

    // ---- SDK-only helpers the engine calls on SDK elements ------------------------------------------------------------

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

    internal static void ResolveParagraphInsertNodes(WordParagraph anchor, WordParagraph content,
        out OfficeXmlNode anchorNode, out OfficeXmlNode contentNode) {
        anchorNode = Wrap(anchor._paragraph);
        contentNode = Wrap(content._paragraph);
    }

    /// <summary>Whether a package read failed on a part relationship layout the SDK package reader rejects.</summary>
    internal static bool IsPackageReadException(Exception exception) => exception is OpenXmlPackageException;

    // ---- Wrappers over engine members that still take SDK value types ---------------------------------------------------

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

    /// <summary>
    /// The identifier of the first default style of the <c>w:type</c> token <paramref name="type"/>, as
    /// <see cref="WordStyleCatalog.DefaultStyleId"/> reads it.
    /// </summary>
    internal static string? DefaultStyleId(this WordStyleCatalog catalog, string type) => catalog.DefaultStyleId(StyleType(type));

    /// <summary>Adds the section's header of this type, as <see cref="WordHeadersAndFooters.AddHeaderReference"/>.</summary>
    internal static void AddHeaderReference(WordDocument document, WordSection section, WordHeaderFooterType type) =>
        WordHeadersAndFooters.AddHeaderReference(document, section, type.ToOpenXml());

    /// <summary>Adds the section's footer of this type, as <see cref="WordHeadersAndFooters.AddFooterReference"/>.</summary>
    internal static void AddFooterReference(WordDocument document, WordSection section, WordHeaderFooterType type) =>
        WordHeadersAndFooters.AddFooterReference(document, section, type.ToOpenXml());

    private static WordParagraph SdkCreateDetachedParagraphView(WordDocument document) => new(document, new W.Paragraph());

    private static WordParagraph SdkCreateDetachedStyledParagraph(WordDocument document, string styleId, string text) {
        var paragraph = new W.Paragraph(
            new W.ParagraphProperties(new W.ParagraphStyleId { Val = styleId }),
            new W.Run(new W.Text(text)));
        document.LocalizeBuiltInStyleReferences(Wrap(paragraph));
        return new WordParagraph(document, paragraph, paragraph.GetFirstChild<W.Run>()!);
    }

    private static OfficeXmlNode SdkCreateDetachedParagraph() => Wrap(new W.Paragraph());

    private static OfficeXmlNode SdkCreateDetachedRun() => Wrap(new W.Run());

    private static OfficeXmlNode SdkCreateDetachedPreservedText(string text) =>
        Wrap(new W.Text(text) { Space = SpaceProcessingModeValues.Preserve });

    private static OfficeXmlNode SdkCreateImplicitNoteSeparatorStory(bool endnote, bool continuation) {
        W.FootnoteEndnoteType story = endnote ? new W.Endnote() : new W.Footnote();
        story.Type = continuation ? W.FootnoteEndnoteValues.ContinuationSeparator : W.FootnoteEndnoteValues.Separator;
        story.Id = continuation ? 0 : -1;
        OpenXmlElement mark = continuation ? new W.ContinuationSeparatorMark() : new W.SeparatorMark();
        story.Append(new W.Paragraph(
            new W.ParagraphProperties(new W.SpacingBetweenLines { Line = "240", LineRule = W.LineSpacingRuleValues.Auto }),
            new W.Run(mark)));
        return Wrap(story);
    }

    /// <summary>Makes <paramref name="body"/> the body of the SDK's main document.</summary>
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
}
