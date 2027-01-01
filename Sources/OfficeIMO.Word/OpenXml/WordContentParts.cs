using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// Keeps every chart, SmartArt diagram, embedded object and control in a document on parts of its own. Word can't open a file
/// in which two charts or diagrams refer to the same part, and shows the second of two such objects as a plain picture.
/// </summary>
internal static class WordContentParts {
    private static readonly string[] StoryTypes = {
        WordPackageView.HeaderRelationshipType, WordPackageView.FooterRelationshipType, WordPackageView.FootnotesRelationshipType,
        WordPackageView.EndnotesRelationshipType, WordPackageView.CommentsRelationshipType
    };

    /// <summary>Gives the drawings in <paramref name="copy"/>, cloned within its part, ids and parts of their own.</summary>
    internal static void CopyDrawings(WordDocument document, OfficeXmlNode copy) {
        WordDrawingIdAllocator.Reassign(document, copy);
        CopyParts(copy);
    }

    /// <summary>Gives the charts, diagrams and objects in <paramref name="copy"/>, cloned within its part, their own parts.</summary>
    internal static void CopyParts(OfficeXmlNode copy) => Separate(copy, WordPackageView.OwnedPartContaining(copy), used: null);

    /// <summary>
    /// Copies the parts that several charts, diagrams or objects under <paramref name="root"/> share after a template was
    /// repeated. The first one keeps the part, so a template that was used once leaves no unused one behind.
    /// </summary>
    internal static void Separate(OfficeXmlNode root) =>
        Separate(root, WordPackageView.OwnedPartContaining(root), new HashSet<string>(StringComparer.OrdinalIgnoreCase));

    /// <summary>
    /// Copies the parts that several charts, diagrams or objects in the document's stories share, as in files that earlier
    /// versions saved. Stories without such a part aren't read.
    /// </summary>
    internal static bool Separate(WordPackageView package) {
        bool changed = false;
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (package.Main is not { } main) return false;
        var stories = new List<WordPartView> { main };
        foreach (string type in StoryTypes) stories.AddRange(main.Parts(type));
        foreach (WordPartView story in stories.GroupBy(part => part.PartName).Select(parts => parts.First()))
            if (HasOwnParts(story)) changed |= Separate(story.Root, story, used);
        return changed;
    }

    private static bool Separate(OfficeXmlNode root, WordPartView? owner, HashSet<string>? used) {
        if (owner == null) return false;
        OfficeOpcEditablePackage package = owner.Package.OwnedPackage;
        string relationships = OfficeXmlNamespaces.KnownUri(WordXml.R)!;
        Dictionary<string, WordPackagePartCopier.Link>? links = null;
        // Word writes the content of a text box twice, for itself and for older versions, and both refer to the same parts.
        Dictionary<(OfficeXmlNode Content, string Id), Queue<string>>? alternates = null;
        var shapes = new HashSet<string>(StringComparer.Ordinal);
        bool changed = false;
        foreach (OfficeXmlNode element in root.DescendantElements().Where(RefersToOwnPart).ToList()) {
            (OfficeXmlNode alternate, bool fallback) = AlternateContentOf(element);
            bool copied = false;
            foreach (OfficeXmlAttribute attribute in element.Attributes().Where(attribute => attribute.NamespaceUri == relationships).ToList()) {
                if (fallback && alternates != null && alternates.TryGetValue((alternate, attribute.Value), out Queue<string>? copies)) {
                    // The charts of both copies come in the same order.
                    string shown = copies.Count > 1 ? copies.Dequeue() : copies.Peek();
                    if (shown != attribute.Value) element.SetAttribute(WordXml.R, attribute.LocalName, shown);
                    continue;
                }
                links ??= ReadOwnParts(package, owner);
                if (!links.TryGetValue(attribute.Value, out WordPackagePartCopier.Link link) || link.Part is not { } part) continue;
                if (used != null && used.Add(part)) {
                    Remember(attribute.Value);
                    continue;
                }
                var copier = new WordPackagePartCopier(package, package);
                string copy = copier.Copy(part);
                used?.Add(copy);
                copier.CopyDiagramDrawing(link.Type, copy, owner.PartName, owner.PartName, links);
                string id = owner.AddPartRelationship(link.Type, copy);
                element.SetAttribute(WordXml.R, attribute.LocalName, id);
                Remember(id);
                copied = true;

                void Remember(string current) {
                    if (!alternate.Exists || fallback) return;
                    alternates ??= new();
                    if (!alternates.TryGetValue((alternate, attribute.Value), out Queue<string>? kept)) alternates.Add((alternate, attribute.Value), kept = new());
                    kept.Enqueue(current);
                }
            }
            // Word keeps one object for each shape id, also when the objects have parts of their own.
            if (!fallback && WordEmbeddedObject.ShapeIdOf(element) is { } shape && (!shapes.Add(shape) && used != null || copied) &&
                owner.Package.Document is { } document) {
                shapes.Add(WordEmbeddedObject.AssignNewIds(document, element));
                copied = true;
            }
            changed |= copied;
        }
        return changed;
    }

    /// <summary>The outermost <c>mc:AlternateContent</c> around an element, and whether the element is in its fallback.</summary>
    private static (OfficeXmlNode Content, bool IsFallback) AlternateContentOf(OfficeXmlNode element) {
        OfficeXmlNode content = default;
        bool fallback = false;
        for (OfficeXmlNode branch = element, parent = element.Parent; parent.Exists; branch = parent, parent = parent.Parent) {
            if (parent.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) (content, fallback) = (parent, branch.LocalName == "Fallback");
        }
        return (content, fallback);
    }

    /// <summary>Classic charts and the chart types added in Office 2016 both refer to their part from an element named chart.</summary>
    private static bool RefersToOwnPart(OfficeXmlNode node) => node.LocalName is "chart" or "relIds" or "OLEObject" or "control";

    private static bool HasOwnParts(WordPartView owner) => owner.Package.OwnedPackage.ReadRelationships(owner.PartName)
        .Any(relationship => WordPackagePartCopier.IsCopiedWithContent(relationship.Type));

    private static Dictionary<string, WordPackagePartCopier.Link> ReadOwnParts(OfficeOpcEditablePackage package, WordPartView owner) {
        var links = new Dictionary<string, WordPackagePartCopier.Link>(StringComparer.Ordinal);
        foreach (WordPackagePartCopier.Link link in WordPackagePartCopier.Links(package, owner.PartName)) {
            if (link.Part != null && WordPackagePartCopier.IsCopiedWithContent(link.Type) && !links.ContainsKey(link.Id)) links.Add(link.Id, link);
        }
        return links;
    }
}
