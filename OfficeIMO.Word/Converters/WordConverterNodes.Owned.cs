using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

// The converter reads over OfficeIMO's own package, used while a document holds one, so a conversion never opens the SDK
// package part way through and every node it keys on stays the node the model hands out.
internal static partial class WordConverterNodes {
    /// <summary>The owned package of <paramref name="document"/>, or null once the SDK package holds it.</summary>
    private static WordPackageModel? OwnedModelOf(WordDocument? document) => document?._ownedModel;

    /// <summary>The root of the main part's first related part of <paramref name="relationshipType"/> in the owned package.</summary>
    /// <remarks>The part's tree is registered with the document, so paragraphs read from it stay owned paragraphs.</remarks>
    private static OfficeXmlNode OwnedMainPartRoot(WordDocument document, string relationshipType, int namespaceId, string localName) {
        WordPartView? part = WordPackageView.For(document).Main?.FirstPart(relationshipType);
        OfficeXmlNode root = part?.RootNamed(namespaceId, localName) ?? default;
        if (root.Tree is { } tree && !document.IsDisposed) document.RegisterRunningStory(part!.PartName, tree);
        return root;
    }

    private static bool OwnedMainHasPart(WordDocument document, string relationshipType) =>
        WordPackageView.For(document).Main?.FirstPart(relationshipType) != null;

    /// <summary>The <c>w:document</c> root of the owned main part.</summary>
    private static OfficeXmlNode OwnedDocumentNode(WordPackageModel model) => new(model.Document, model.Document.Root);

    /// <summary>The <c>w:body</c> of the owned main part, or <see cref="OfficeXmlNode.None"/>.</summary>
    private static OfficeXmlNode OwnedBodyNode(WordPackageModel model) =>
        OwnedDocumentNode(model).Child(WordXml.W, "body");

    /// <summary>The root of the part that holds an owned element, or <see cref="OfficeXmlNode.None"/> for a detached tree.</summary>
    private static OfficeXmlNode OwnedPartRoot(OfficeXmlNode element) =>
        WordPackageView.OwnedPartContaining(element) is { } part ? new OfficeXmlNode(element.Tree!, element.Tree!.Root) : default;

    private static WordPartView? OwnedRelatedPart(OfficeXmlNode element, string? relationshipId) =>
        string.IsNullOrEmpty(relationshipId) ? null : WordPackageView.OwnedPartContaining(element)?.GetPartById(relationshipId!);

    private static byte[]? ReadOwnedPartBytes(WordPartView part, long maxBytes) {
        if (maxBytes < 0L) return null;
        using Stream stream = part.OpenRead();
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

    private const string WebSettingsRelationshipType = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "webSettings";

    /// <summary>The parts the HTML export inspects, read from the owned package, in the order the SDK path reads them.</summary>
    private static IEnumerable<(OfficeXmlNode Root, string PartUri, long StreamedElements)> OwnedHtmlExportRoots(
        WordDocument document, WordPackageModel model, bool includeCustomProperties) {
        WordPartView? main = WordPackageView.For(document).Main;
        if (main == null) yield break;
        if (includeCustomProperties) {
            OfficeXmlNode custom = model.CustomPropertiesRoot(create: false);
            if (custom.Exists && WordPackageView.OwnedPartContaining(custom) is { } customPart) yield return (custom, customPart.PartName, 0);
        }

        foreach (WordFieldInventory.NodeFieldRoot root in WordFieldInventory.EnumerateFieldRoots(main)) {
            yield return (root.Root, root.PartUri, 0);
        }
        var chartParts = new HashSet<string>(StringComparer.Ordinal);
        IEnumerable<WordPartView> stories = new[] { main }
            .Concat(main.Parts(WordPackageView.HeaderRelationshipType))
            .Concat(main.Parts(WordPackageView.FooterRelationshipType));
        if (main.FirstPart(WordPackageView.FootnotesRelationshipType) is { } footnotes) stories = stories.Append(footnotes);
        if (main.FirstPart(WordPackageView.EndnotesRelationshipType) is { } endnotes) stories = stories.Append(endnotes);
        foreach (WordPartView story in stories) {
            foreach (WordPartView chart in story.ChildParts().Where(IsChartPart)) {
                if (chartParts.Add(chart.PartName) && chart.Root.Exists) yield return (chart.Root, chart.PartName, 0);
                foreach (WordPartView presentation in chart.ChildParts().Where(IsChartPart)) {
                    if (chartParts.Add(presentation.PartName) && presentation.Root.Exists)
                        yield return (presentation.Root, presentation.PartName, 0);
                }
            }
        }
        foreach ((string relationshipType, int namespaceId, string localName) in new[] {
                     (WordPackageView.CommentsRelationshipType, WordXml.W, "comments"),
                     (WordPackageView.StylesRelationshipType, WordXml.W, "styles"),
                     (WordPackageView.StylesWithEffectsRelationshipType, WordXml.W, "styles"),
                     (WordPackageView.NumberingRelationshipType, WordXml.W, "numbering"),
                     (WordPackageView.ThemeRelationshipType, WordXml.A, "theme"),
                     (WordPackageView.FontTableRelationshipType, WordXml.W, "fonts"),
                     (WordPackageView.SettingsRelationshipType, WordXml.W, "settings"),
                     (WebSettingsRelationshipType, WordXml.W, "webSettings") }) {
            if (main.FirstPart(relationshipType) is not { } part) continue;
            OfficeXmlNode root = part.RootNamed(namespaceId, localName);
            if (root.Exists) yield return (root, part.PartName, 0);
        }

        static bool IsChartPart(WordPartView part) =>
            part.ContentType?.IndexOf("chart", StringComparison.OrdinalIgnoreCase) >= 0;
    }

    /// <summary>The header and footer roots of the owned main part with the relationship identifiers that reach them, headers first.</summary>
    private static List<(OfficeXmlNode Root, string RelationshipId)> OwnedHeaderFooterRoots(WordDocument document) {
        var roots = new List<(OfficeXmlNode, string)>();
        if (WordPackageView.For(document).Main is not { } main) return roots;
        foreach ((string relationshipType, string localName) in new[] {
                     (WordPackageView.HeaderRelationshipType, "hdr"), (WordPackageView.FooterRelationshipType, "ftr") }) {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (WordPartRelationship relationship in main.Relationships) {
                if (!string.Equals(relationship.Type, relationshipType, StringComparison.Ordinal)) continue;
                if (main.GetPartById(relationship.Id) is not { } part || !seen.Add(part.PartName)) continue;
                OfficeXmlNode root = part.RootNamed(WordXml.W, localName);
                if (root.Exists) roots.Add((root, relationship.Id));
            }
        }
        return roots;
    }

    /// <summary>
    /// The first identifier the owned main part gives the story's header part (<paramref name="header"/>) or footer part,
    /// or null when the story has no such part or the main part doesn't reference it.
    /// </summary>
    private static string? OwnedMainPartRelationshipId(WordHeaderFooter story, bool header) {
        if (story.StoryPartName is not { } partName || WordPackageView.For(story.Document).Main is not { } main) return null;
        string relationshipType = header ? WordPackageView.HeaderRelationshipType : WordPackageView.FooterRelationshipType;
        foreach (WordPartRelationship relationship in main.Relationships) {
            if (!string.Equals(relationship.Type, relationshipType, StringComparison.Ordinal)) continue;
            if (main.GetPartById(relationship.Id) is { } part && string.Equals(part.PartName, partName, StringComparison.OrdinalIgnoreCase))
                return relationship.Id;
        }
        return null;
    }

    /// <summary>The target of an external hyperlink relationship from the owned part that holds the paragraph, or null.</summary>
    private static Uri? OwnedExternalHyperlinkTarget(WordParagraph paragraph, string? relationshipId) {
        if (string.IsNullOrEmpty(relationshipId)) return null;
        WordPartView? part = WordPackageView.OwnedPartContaining(paragraph.ParagraphNode);
        if (part == null) return null;
        foreach (WordPartRelationship relationship in part.Relationships) {
            if (!string.Equals(relationship.Id, relationshipId, StringComparison.Ordinal)) continue;
            if (!relationship.IsExternal || !string.Equals(relationship.Type, WordPackageView.HyperlinkRelationshipType, StringComparison.Ordinal)) return null;
            if (relationship.TargetUri != null) return relationship.TargetUri;
            return relationship.Target != null && Uri.TryCreate(relationship.Target, UriKind.RelativeOrAbsolute, out Uri? uri) ? uri : null;
        }
        return null;
    }

    /// <summary>Whether an owned element is one the SDK reads as a leaf text element, whose text is its content.</summary>
    private static bool IsOwnedLeafText(OfficeXmlNode element) {
        int ns = element.NamespaceId;
        string name = element.LocalName;
        if (ns == WordXml.W) return name is "t" or "delText" or "instrText" or "delInstrText";
        if (ns == WordXml.M || ns == WordXml.A) return name == "t";
        if (ns == WordXml.Wp) return name is "posOffset" or "align";
        if (ns == WordXml.C) return name is "v" or "f" or "formatCode" or "separator" or "name";
        return false;
    }
}
