using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Xml.Linq;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// The SDK side of <see cref="WordPackageView"/>: the one place where readers that walk a Word package's markup meet a
/// package the Open XML SDK holds. Everything here takes and returns <see cref="object"/> or OfficeIMO types, so the
/// readers name no SDK type. It goes away with the SDK.
/// </summary>
internal sealed partial class WordPackageView {
    private static object SdkPackageOf(WordDocument document) => document._wordprocessingDocument;

    private static IEnumerable<object> SdkPackageRootParts(object document) =>
        ((WordprocessingDocument)document).Parts.Select(pair => (object)pair.OpenXmlPart);

    private static object? SdkMainPart(object document) => ((WordprocessingDocument)document).MainDocumentPart;

    internal static string SdkPartName(object part) => ((OpenXmlPart)part).Uri.ToString();

    internal static string? SdkContentType(object part) => ((OpenXmlPart)part).ContentType;

    internal static bool SdkIsImagePart(object part) => part is ImagePart;

    internal static string SdkAddDiagramPart(object owner, WordDiagramPartKind kind, byte[] content) {
        var part = (OpenXmlPart)owner;
        OpenXmlPart added = kind switch {
            WordDiagramPartKind.Layout => part.AddNewPart<DiagramLayoutDefinitionPart>(),
            WordDiagramPartKind.Colors => part.AddNewPart<DiagramColorsPart>(),
            WordDiagramPartKind.Style => part.AddNewPart<DiagramStylePart>(),
            WordDiagramPartKind.Data => part.AddNewPart<DiagramDataPart>(),
            _ => part.AddNewPart<DiagramPersistLayoutPart>()
        };
        using (var stream = new MemoryStream(content, writable: false)) added.FeedData(stream);
        return part.GetIdOfPart(added);
    }

    internal static XDocument SdkReadEmptyDiagramData(object dataPart) => ((DiagramDataPart)dataPart).DataModelRoot is { } root
        ? XDocument.Parse(root.OuterXml) : throw new InvalidOperationException("SmartArt data part is empty.");

    internal static object? SdkRootElement(object part, bool onlyIfLoaded = false) {
        var openXmlPart = (OpenXmlPart)part;
        return onlyIfLoaded && !openXmlPart.IsRootElementLoaded ? null : openXmlPart.RootElement;
    }

    /// <summary>Whether the part is a styles part the SDK has not loaded, in a package that reads markup as written.</summary>
    internal static bool SdkIsUnloadedStylesPart(object part) =>
        part is StylesPart stylesPart && !stylesPart.IsRootElementLoaded &&
        stylesPart.OpenXmlPackage.MarkupCompatibilityProcessSettings.ProcessMode == DocumentFormat.OpenXml.Packaging.MarkupCompatibilityProcessMode.NoProcess;

    internal static List<WordPartRelationship> SdkRelationships(object part) {
        var owner = (OpenXmlPart)part;
        var relationships = new List<WordPartRelationship>();
        foreach (IdPartPair pair in owner.Parts) {
            relationships.Add(new WordPartRelationship(pair.RelationshipId, pair.OpenXmlPart.RelationshipType, pair.OpenXmlPart.Uri.ToString(), isExternal: false));
        }
        foreach (ExternalRelationship relationship in owner.ExternalRelationships) {
            relationships.Add(new WordPartRelationship(relationship.Id, relationship.RelationshipType, relationship.Uri.OriginalString, isExternal: true));
        }
        foreach (HyperlinkRelationship relationship in owner.HyperlinkRelationships) {
            relationships.Add(new WordPartRelationship(relationship.Id, HyperlinkRelationshipType, relationship.Uri.OriginalString, relationship.IsExternal, relationship.Uri));
        }
        return relationships;
    }

    internal static object? SdkPartById(object part, string id) {
        try {
            return ((OpenXmlPart)part).GetPartById(id);
        } catch (ArgumentOutOfRangeException) {
            return null;
        }
    }

    internal static Stream SdkOpenRead(object part) => ((OpenXmlPart)part).GetStream(FileMode.Open, FileAccess.Read);

    internal static void SdkReplaceContent(object part, byte[] bytes) {
        using Stream stream = ((OpenXmlPart)part).GetStream(FileMode.Create, FileAccess.Write);
        stream.Write(bytes, 0, bytes.Length);
    }

    internal static string SdkAddBibliographyPart(object part, byte[] content) {
        var main = (MainDocumentPart)part;
        CustomXmlPart bibliography = main.AddCustomXmlPart(CustomXmlPartType.Bibliography);
        try {
            SdkReplaceContent(bibliography, content);
            return bibliography.Uri.ToString();
        } catch {
            main.DeletePart(bibliography);
            throw;
        }
    }

    internal static object SdkAddCoverPageDataPart(object part, byte[] content, byte[] properties) {
        var main = (MainDocumentPart)part;
        CustomXmlPart data = main.AddCustomXmlPart(CustomXmlPartType.CustomXml);
        try {
            SdkReplaceContent(data, content);
            SdkReplaceContent(data.AddNewPart<CustomXmlPropertiesPart>(), properties);
            return data;
        } catch {
            main.DeletePart(data);
            throw;
        }
    }

    internal static string SdkAddAlternativeFormatPart(object part, WordAlternativeFormatImportPartType type, byte[] content) {
        var main = (MainDocumentPart)part;
        PartTypeInfo format = type switch {
            WordAlternativeFormatImportPartType.Html => AlternativeFormatImportPartType.Html,
            WordAlternativeFormatImportPartType.Rtf => AlternativeFormatImportPartType.Rtf,
            WordAlternativeFormatImportPartType.TextPlain => AlternativeFormatImportPartType.TextPlain,
            _ => throw new InvalidOperationException("Unsupported format type")
        };
        AlternativeFormatImportPart target = main.AddAlternativeFormatImportPart(format);
        try {
            SdkReplaceContent(target, content);
            return main.GetIdOfPart(target);
        } catch {
            main.DeletePart(target);
            throw;
        }
    }

    internal static object SdkAddNotesPart(object part, string name, Stream content) {
        var main = (MainDocumentPart)part;
        OpenXmlPart notes = name == "footnotes" ? main.AddNewPart<FootnotesPart>() : main.AddNewPart<EndnotesPart>();
        try {
            notes.FeedData(content);
            return notes;
        } catch {
            main.DeletePart(notes);
            throw;
        }
    }

    internal static void SdkDeletePart(object part, string id) => ((OpenXmlPart)part).DeletePart(id);

    internal static void SdkDeleteHyperlinks(object part, HashSet<string> ids) {
        var owner = (OpenXmlPart)part;
        foreach (HyperlinkRelationship link in owner.HyperlinkRelationships.ToArray()) {
            if (ids.Contains(link.Id)) owner.DeleteReferenceRelationship(link);
        }
    }

    internal static object SdkEnsureFontTablePart(object part) {
        var main = (MainDocumentPart)part;
        FontTablePart fontTable = main.FontTablePart ?? main.AddNewPart<FontTablePart>();
        fontTable.Fonts ??= new Fonts();
        return fontTable;
    }

    internal static string SdkAddTrueTypeFont(object part, byte[] content) {
        var fontTable = (FontTablePart)part;
        FontPart font = fontTable.AddFontPart(FontPartType.FontTtf);
        try {
            SdkReplaceContent(font, content);
            return fontTable.GetIdOfPart(font);
        } catch {
            fontTable.DeletePart(font);
            throw;
        }
    }

    internal static string SdkAddImagePart(object part, string contentType, Stream content) {
        var owner = (OpenXmlPart)part;
        ImagePart imagePart = owner switch {
            MainDocumentPart mainDocumentPart => mainDocumentPart.AddImagePart(contentType),
            HeaderPart headerPart => headerPart.AddImagePart(contentType),
            FooterPart footerPart => footerPart.AddImagePart(contentType),
            FootnotesPart footnotesPart => footnotesPart.AddImagePart(contentType),
            EndnotesPart endnotesPart => endnotesPart.AddImagePart(contentType),
            WordprocessingCommentsPart commentsPart => commentsPart.AddImagePart(contentType),
            _ => throw new InvalidOperationException("Images cannot be copied into this document part.")
        };
        imagePart.FeedData(content);
        return owner.GetIdOfPart(imagePart);
    }

    internal static string SdkAddEmbeddedPackagePart(object part, string contentType, byte[] content) {
        var owner = (OpenXmlPart)part;
        EmbeddedPackagePart package = owner switch {
            MainDocumentPart mainDocumentPart => mainDocumentPart.AddEmbeddedPackagePart(contentType),
            HeaderPart headerPart => headerPart.AddEmbeddedPackagePart(contentType),
            FooterPart footerPart => footerPart.AddEmbeddedPackagePart(contentType),
            FootnotesPart footnotesPart => footnotesPart.AddEmbeddedPackagePart(contentType),
            EndnotesPart endnotesPart => endnotesPart.AddEmbeddedPackagePart(contentType),
            WordprocessingCommentsPart commentsPart => commentsPart.AddEmbeddedPackagePart(contentType),
            _ => throw new InvalidOperationException("Embedded objects cannot be added to this document part.")
        };
        using (var stream = new MemoryStream(content, writable: false)) package.FeedData(stream);
        return owner.GetIdOfPart(package);
    }

    internal static string SdkAddExternalRelationship(object part, string type, string uri) =>
        ((OpenXmlPart)part).AddExternalRelationship(type, new Uri(uri, UriKind.RelativeOrAbsolute)).Id;

    internal static string SdkAddHyperlinkRelationship(object part, string uri, bool isExternal) =>
        ((OpenXmlPart)part).AddHyperlinkRelationship(new Uri(uri, UriKind.RelativeOrAbsolute), isExternal).Id;

    // ---- Elements -------------------------------------------------------------------------------------------

    /// <summary>The attributes of an SDK element as the SDK reports them: without namespace declarations.</summary>
    internal static void SdkAttributes(object element, List<WordXmlAttribute> attributes) {
        foreach (DocumentFormat.OpenXml.OpenXmlAttribute attribute in ((DocumentFormat.OpenXml.OpenXmlElement)element).GetAttributes()) {
            attributes.Add(new WordXmlAttribute(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, attribute.Value ?? string.Empty));
        }
    }

    internal static void SdkSetAttribute(object element, string prefix, string localName, string namespaceUri, string value) =>
        ((DocumentFormat.OpenXml.OpenXmlElement)element).SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute(prefix, localName, namespaceUri, value));

    internal static void SdkRemoveAttribute(object element, string localName, string namespaceUri) =>
        ((DocumentFormat.OpenXml.OpenXmlElement)element).RemoveAttribute(localName, namespaceUri);

    internal static string? SdkLookupNamespace(object element, string prefix) => ((DocumentFormat.OpenXml.OpenXmlElement)element).LookupNamespace(prefix);

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<WordPartView, System.Runtime.CompilerServices.StrongBox<Numbering?>> NumberingByPart = new();

    /// <summary>The list numbering text of a numbering part the SDK package holds; false for a part of OfficeIMO's own package.</summary>
    internal static bool TrySdkListNumberingSignature(WordPartView? numberingPart, string numberId, string level, bool compareGeneratedIds, out string text) {
        text = numberingPart?.SdkPart != null ? SdkListNumberingSignature(numberingPart, numberId, level, compareGeneratedIds) : string.Empty;
        return numberingPart?.SdkPart != null;
    }

    /// <summary>The numbering definition text of a numbering part the SDK package holds; false for a part of OfficeIMO's own package.</summary>
    internal static bool TrySdkNumberingDefinitionSignature(WordPartView? numberingPart, int numberingId, string level, out string text) {
        text = numberingPart?.SdkPart != null ? SdkNumberingDefinitionSignature(numberingPart, numberingId, level) : string.Empty;
        return numberingPart?.SdkPart != null;
    }

    /// <summary>
    /// The numbering definition text of a list item as reports carry it: copies of its <c>w:num</c> and <c>w:abstractNum</c>
    /// with volatile and, unless they are compared, generated identifiers cleared, then the level and level override in
    /// use, each written as the SDK writes markup it read from the numbering part. A part of OfficeIMO's own package is read
    /// into an SDK numbering element once, as the SDK reads it from a package, since reading markup out of a package
    /// context spells some attributes differently.
    /// </summary>
    internal static string SdkListNumberingSignature(WordPartView? numberingPart, string numberId, string level, bool compareGeneratedIds) {
        Numbering? numbering = GetSdkNumbering(numberingPart);
        if (numbering == null || string.IsNullOrWhiteSpace(numberId)) {
            return string.Empty;
        }

        NumberingInstance? instance = numbering.Elements<NumberingInstance>()
            .FirstOrDefault(item => string.Equals(
                item.NumberID?.Value.ToString(System.Globalization.CultureInfo.InvariantCulture),
                numberId,
                StringComparison.Ordinal));
        if (instance == null) {
            return string.Empty;
        }

        int? abstractNumberId = instance.AbstractNumId?.Val?.Value;
        AbstractNum? abstractNum = abstractNumberId.HasValue
            ? numbering.Elements<AbstractNum>().FirstOrDefault(item => item.AbstractNumberId?.Value == abstractNumberId.Value)
            : null;

        var instanceClone = (NumberingInstance)instance.CloneNode(true);
        var abstractClone = (AbstractNum?)abstractNum?.CloneNode(true);
        if (abstractClone != null) {
            abstractClone.RemoveAllChildren<Nsid>();
            abstractClone.RemoveAllChildren<TemplateCode>();
            foreach (Level item in abstractClone.Descendants<Level>()) {
                item.TemplateCode = null;
            }
        }

        if (!compareGeneratedIds) {
            instanceClone.NumberID = 0;
            AbstractNumId? abstractNumId = instanceClone.GetFirstChild<AbstractNumId>();
            if (abstractNumId != null) {
                abstractNumId.Val = 0;
            }

            if (abstractClone != null) {
                abstractClone.AbstractNumberId = 0;
            }
        }

        Level? resolvedLevel = abstractClone?
            .Elements<Level>()
            .FirstOrDefault(item => string.Equals(
                item.LevelIndex?.Value.ToString(System.Globalization.CultureInfo.InvariantCulture),
                level,
                StringComparison.Ordinal));
        LevelOverride? resolvedOverride = instanceClone
            .Elements<LevelOverride>()
            .FirstOrDefault(item => string.Equals(
                item.LevelIndex?.Value.ToString(System.Globalization.CultureInfo.InvariantCulture),
                level,
                StringComparison.Ordinal));

        return string.Join(
            "|",
            instanceClone.OuterXml,
            abstractClone?.OuterXml ?? string.Empty,
            resolvedLevel?.OuterXml ?? string.Empty,
            resolvedOverride?.OuterXml ?? string.Empty);
    }

    /// <summary>
    /// The numbering definition a paragraph's numbering refers to, as paragraph match text carries it: the
    /// <c>w:abstractNum</c> and <c>w:num</c> with their identifiers cleared, written as the SDK writes markup it read
    /// from the numbering part, or the identifier that could not be resolved. Similarity scores read this text, so it is
    /// kept as it was.
    /// </summary>
    internal static string SdkNumberingDefinitionSignature(WordPartView? numberingPart, int numberingId, string level) {
        Numbering? numbering = GetSdkNumbering(numberingPart);
        if (numbering == null) {
            return numberingId.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        NumberingInstance? instance = numbering.Elements<NumberingInstance>()
            .FirstOrDefault(item => item.NumberID?.Value == numberingId);
        if (instance == null) {
            return numberingId.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        int? abstractNumberId = instance.AbstractNumId?.Val?.Value;
        if (abstractNumberId == null) {
            return numberingId.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        AbstractNum? abstractNum = numbering.Elements<AbstractNum>()
            .FirstOrDefault(item => item.AbstractNumberId?.Value == abstractNumberId.Value);
        if (abstractNum == null) {
            return abstractNumberId.Value.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        var clonedAbstract = (AbstractNum)abstractNum.CloneNode(true);
        clonedAbstract.AbstractNumberId = 0;
        var clonedInstance = (NumberingInstance)instance.CloneNode(true);
        clonedInstance.NumberID = 0;
        if (clonedInstance.AbstractNumId != null) {
            clonedInstance.AbstractNumId.Val = 0;
        }

        return clonedAbstract.OuterXml + "|instance:" + clonedInstance.OuterXml + "|level:" + level;
    }

    private static Numbering? GetSdkNumbering(WordPartView? numberingPart) =>
        numberingPart == null ? null
        : numberingPart.SdkPart is NumberingDefinitionsPart sdkPart ? sdkPart.Numbering
        : NumberingByPart.GetValue(numberingPart, ReadNumbering).Value;

    // The numbering part's content read through a numbering part of a small in-memory package.
    private static System.Runtime.CompilerServices.StrongBox<Numbering?> ReadNumbering(WordPartView part) {
        using var stream = new MemoryStream();
        using WordprocessingDocument package = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document);
        NumberingDefinitionsPart numberingPart = package.AddMainDocumentPart().AddNewPart<NumberingDefinitionsPart>();
        using (Stream content = part.OpenRead()) numberingPart.FeedData(content);
        return new System.Runtime.CompilerServices.StrongBox<Numbering?>((Numbering?)numberingPart.Numbering?.CloneNode(true));
    }

    // ---- Engine state the SDK package carries ---------------------------------------------------------------

    /// <summary>Gives drawings under <paramref name="element"/> identifiers unused in the SDK package.</summary>
    internal static void ReassignDrawingIds(object sdkDocument, OfficeXmlNode element) =>
        WordDrawingIdAllocator.Reassign((WordprocessingDocument)sdkDocument, (DocumentFormat.OpenXml.OpenXmlElement)element.SdkElement!);

    // ---- Elements behind engine objects --------------------------------------------------------------------

    internal static OfficeXmlNode ElementOf(WordParagraph paragraph) => paragraph.ParagraphNode;

    internal static OfficeXmlNode ElementOf(WordTable table) => table.TableNode;

    internal static OfficeXmlNode ElementOf(WordTableRow row) => row.RowNode;

    internal static OfficeXmlNode ElementOf(WordTableCell cell) => cell.CellNode;
}
