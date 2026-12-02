using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Word;

// SDK-typed members that styles, table cells, cover pages and tables of contents still hand to callers that read the
// SDK's elements. Each forwards to the node-based implementation; they go when those callers read nodes.

public sealed partial class WordStyle {
    /// <summary>The style definition as the SDK element <see cref="WordTableStyleRegionFormat"/> reads.</summary>
    internal Style Element => (Style)Node.SdkElement!;
}

public partial class WordTableCell {
    // The SDK's XML comments and processing instructions are physical children too.
    internal static IEnumerable<OfficeXmlNode> PhysicalChildren(OfficeXmlNode cell) =>
        cell.SdkElement is OpenXmlElement element
            ? element.ChildElements.Select(OfficeXmlNode.FromSdk)
            : OpenXml.WordXml.Elements(cell);

    private void EnsureParagraphCanBeInserted(OfficeXmlNode cell, WordParagraph paragraph, string operationDescription) =>
        WordParagraph.EnsureParagraphCanBeInserted(_document, (TableCell)cell.SdkElement!, paragraph, operationDescription);

    private WordEmbeddedDocument WrapEmbeddedDocument(OfficeXmlNode altChunk) =>
        new(_document, (AltChunk)altChunk.SdkElement!);
}

internal static partial class WordTableOfContentStyles {
    internal static void EnsureDefined(DocumentFormat.OpenXml.Packaging.StyleDefinitionsPart? part) {
        if (part?.Styles is not { } styles) return;
        var document = part.OpenXmlPackage as DocumentFormat.OpenXml.Packaging.WordprocessingDocument;
        OfficeXmlNode body = OfficeXmlNode.FromSdk(document?.MainDocumentPart?.Document?.Body);
        if (EnsureDefined(OfficeXmlNode.FromSdk(styles), body)) styles.Save();
    }
}

public partial class WordCoverPage {
    /// <summary>Wraps a cover page the section reader found as an SDK element.</summary>
    internal WordCoverPage(WordDocument wordDocument, SdtBlock sdtBlock) : this(wordDocument, OfficeXmlNode.FromSdk(sdtBlock)) {
    }

    /// <summary>Gets the underlying structured document tag block for internal converters.</summary>
    internal SdtBlock SdtBlock => (SdtBlock)_sdt.SdkElement!;

    private static OfficeXmlNode CreateTemplate(WordCoverPageTemplate template) =>
        OfficeXmlNode.FromSdk(WordEmbeddedMarkup.CreateBuildingBlock(WordEmbeddedMarkup.CoverPages, template.ToString(), nameof(template)));

    // Cover pages are inserted into the package the SDK holds, where the section reader finds them.
    private static OfficeXmlNode GetSdkBody(WordDocument document) =>
        OfficeXmlNode.FromSdk(document._wordprocessingDocument?.MainDocumentPart?.Document?.Body);
}
