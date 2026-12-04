using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using W15 = DocumentFormat.OpenXml.Office2013.Word;

namespace OfficeIMO.TestSupport.OpenXml;

/// <summary>
/// Finds, reads, adds and removes the parts of a Word document's package in tests without moving the document onto the
/// Open XML SDK. Parts are <see cref="WordPartView"/>s; their markup reads and edits through <see cref="WordPartXml"/>.
/// </summary>
internal static class WordPackageXml {
    internal const string CommentsExRelationshipType = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
    internal const string ExtendedPropertiesRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
    internal const string GlossaryRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument";

    /// <summary>
    /// Edits saved package bytes with the Open XML SDK, the way another producer would change a file, and returns the
    /// edited bytes. Package-level edits (new or deleted parts, data parts, relationships) go through here.
    /// </summary>
    internal static byte[] EditSaved(byte[] bytes, Action<WordprocessingDocument> edit) {
        using var stream = new MemoryStream();
        stream.Write(bytes, 0, bytes.Length);
        stream.Position = 0;
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) edit(package);
        return stream.ToArray();
    }

    /// <summary>
    /// Opens what <paramref name="document"/> would save as a read-only SDK package, for validation and inspection. Edits
    /// to it don't reach the document.
    /// </summary>
    internal static WordprocessingDocument OpenSaved(WordDocument document) =>
        WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);

    /// <summary>Saves <paramref name="document"/>, edits the saved package with the SDK and loads the result.</summary>
    internal static WordDocument EditSavedAndLoad(WordDocument document, Action<WordprocessingDocument> edit) =>
        WordDocument.Load(new MemoryStream(EditSaved(document.ToBytes(), edit)));

    /// <summary>The main part.</summary>
    internal static WordPartView Main(WordDocument document) =>
        WordPackageView.For(document).Main ?? throw new InvalidOperationException("The document has no main part.");

    /// <summary>The parts the main part relates to with <paramref name="relationshipType"/>, in relationship order.</summary>
    internal static IReadOnlyList<WordPartView> Parts(WordDocument document, string relationshipType) =>
        Main(document).Parts(relationshipType).ToList();

    /// <summary>The parts the package itself relates to with <paramref name="relationshipType"/>, such as the extended properties.</summary>
    internal static IReadOnlyList<WordPartView> PackageParts(WordDocument document, string relationshipType) {
        WordPackageView package = OwnedView(document);
        return WordPartView.ReadOwnedRelationships(package.OwnedPackage, null)
            .Where(relationship => !relationship.IsExternal && relationship.Type == relationshipType && relationship.Target != null
                && package.OwnedPackage.PartExists(relationship.Target))
            .Select(relationship => package.OwnedPart(relationship.Target!))
            .ToList();
    }

    /// <summary>The custom XML parts of the main part.</summary>
    internal static IReadOnlyList<WordPartView> CustomXmlParts(WordDocument document) =>
        Parts(document, WordPackageView.CustomXmlRelationshipType);

    /// <summary>Every part reachable from the package, the package-level parts included.</summary>
    internal static IReadOnlyList<WordPartView> AllParts(WordDocument document) => OwnedView(document).EnumerateParts(10_000).ToList();

    /// <summary>A part's content as text.</summary>
    internal static string Text(WordPartView part) => Encoding.UTF8.GetString(part.ReadBytes());

    /// <summary>A part's content as an <see cref="XDocument"/>, for parts without SDK types such as custom XML.</summary>
    internal static XDocument XDocument(WordPartView part) {
        using var stream = new MemoryStream(part.ReadBytes(), writable: false);
        return System.Xml.Linq.XDocument.Load(stream, LoadOptions.PreserveWhitespace);
    }

    /// <summary>A part's root as the SDK types parse it, as <see cref="WordPartXml"/> reads the parts it names.</summary>
    internal static T Root<T>(WordPartView part, Func<string, T> parse) where T : OpenXmlElement =>
        WordPartXml.ReadPart(part, parse) ?? throw new InvalidOperationException($"The part {part.PartName} has no markup.");

    /// <summary>Applies <paramref name="edit"/> to a part's root and writes the result back.</summary>
    internal static void Edit<T>(WordDocument document, WordPartView part, Func<string, T> parse, Action<T> edit) where T : OpenXmlElement =>
        WordPartXml.EditPart(document, part, parse, edit);

    /// <summary>Replaces a part's content.</summary>
    internal static void Replace(WordPartView part, byte[] content) => part.ReplaceContent(content);

    internal static W15.CommentsEx? CommentsEx(WordDocument document) =>
        Parts(document, CommentsExRelationshipType).FirstOrDefault() is { } part ? Root(part, xml => new W15.CommentsEx(xml)) : null;

    internal static void EditCommentsEx(WordDocument document, Action<W15.CommentsEx> edit) =>
        Edit(document, Parts(document, CommentsExRelationshipType).FirstOrDefault()
            ?? throw new InvalidOperationException("The document has no comments extended part."), xml => new W15.CommentsEx(xml), edit);

    /// <summary>The extended (application) properties part, or null when the package has none.</summary>
    internal static WordPartView? ExtendedProperties(WordDocument document) =>
        PackageParts(document, ExtendedPropertiesRelationshipType).FirstOrDefault();

    /// <summary>
    /// Adds a part named <paramref name="partName"/> (or a free name with the same stem) and relates it from
    /// <paramref name="sourcePartName"/>, the package itself when null. Returns the part and its relationship id.
    /// </summary>
    internal static (WordPartView Part, string RelationshipId) AddPart(WordDocument document, string? sourcePartName,
        string relationshipType, string contentType, string partName, byte[] content) {
        WordPackageView view = OwnedView(document);
        OfficeOpcEditablePackage package = view.OwnedPackage;
        string extension = Path.GetExtension(partName);
        string stem = partName.Substring(0, partName.Length - extension.Length);
        string name = partName;
        for (int index = 1; package.PartExists(name); index++) {
            name = stem + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + extension;
        }
        string id;
        using (OfficeOpcEditablePackage.Edit edit = package.BeginEdit()) {
            package.CreateBinaryPart(name, contentType, content);
            id = package.AddRelationship(sourcePartName, relationshipType, name, id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
            edit.Commit();
        }
        document._ownedModel!.MarkChanged();
        return (view.OwnedPart(name), id);
    }

    /// <summary>Removes a part, its own relationships and every relationship to it from the package and the parts that point at it.</summary>
    internal static void DeletePart(WordDocument document, WordPartView part) {
        WordPackageView view = OwnedView(document);
        OfficeOpcEditablePackage package = view.OwnedPackage;
        string identity = OfficeOpcPackage.GetPartIdentity(part.PartName);
        var sources = new List<string?> { null };
        sources.AddRange(view.EnumerateParts(10_000).Select(source => (string?)source.PartName));
        foreach (string? source in sources) {
            if (source != null && !package.PartExists(source)) continue;
            OfficeXmlTree relationships = package.GetRelationships(source);
            if (relationships.Root == OfficeXmlTree.NoNode) continue;
            var remove = new List<int>();
            for (int child = relationships.FirstChildOf(relationships.Root); child != OfficeXmlTree.NoNode; child = relationships.NextSiblingOf(child)) {
                if (relationships.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
                string? id = relationships.GetAttribute(child, OfficeXmlNamespaces.None, "Id");
                string? target = id == null ? null : package.GetRelationshipTarget(source, id);
                if (target != null && OfficeOpcPackage.GetPartIdentity(target) == identity) remove.Add(child);
            }
            foreach (int child in remove) relationships.Remove(child);
        }
        package.DeletePart(OfficeOpcPartNames.GetRelationshipsPartName(part.PartName));
        package.DeletePart(part.PartName);
        document._ownedModel!.MarkChanged();
    }

    private static WordPackageView OwnedView(WordDocument document) {
        if (document._ownedModel == null) throw new InvalidOperationException("The document is held by the Open XML SDK.");
        return WordPackageView.For(document);
    }
}
