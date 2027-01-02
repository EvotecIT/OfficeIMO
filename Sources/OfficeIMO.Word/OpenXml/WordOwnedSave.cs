using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// The changes a save makes to the package so saved files keep the shape 3.x wrote: a body without final section
/// properties gets Word's default ones, section breaks without a revision identifier get one, the final section
/// properties move before trailing extensions, absolute relationship targets become relative, as Word writes them, and an
/// application version Word can't read is replaced.
/// </summary>
internal static class WordOwnedSave {
    private const int W = OfficeXmlNamespaces.WordprocessingML;

    internal static string ContentTypeForPath(string path) => Path.GetExtension(path).ToLowerInvariant() switch {
        ".docm" => WordFormatCatalog.MacroDocumentContentType,
        ".dotx" => WordFormatCatalog.TemplateContentType,
        ".dotm" => WordFormatCatalog.MacroTemplateContentType,
        _ => WordPackageModel.DocumentMainContentType
    };

    internal static byte[] CopyWithMainContentType(byte[] bytes, string mainPart, string contentType, bool removeMacros, long maxOutputBytes) {
        using var source = new MemoryStream(bytes, writable: false);
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source, leaveOpen: true);
        package.SetOverride(mainPart, contentType);
        if (removeMacros) WordDocument.DeleteOwnedVbaProject(package, mainPart, includePackageRoot: true);
        using var output = new MemoryStream((int)Math.Min(bytes.Length + 1024L, maxOutputBytes));
        using (var limited = new OfficeLimitedWriteStream(output, maxOutputBytes, leaveOpen: true, seekable: true)) package.Save(limited);
        return output.ToArray();
    }


    internal static IEnumerable<string> RelatedParts(WordPackageModel model, params string[] types) =>
        RelatedParts(model, model.MainPartName, types);

    internal static IEnumerable<string> RelatedParts(WordPackageModel model, string? sourcePart, string[] types) =>
        RelatedPartNames(model, sourcePart, types).Where(target => model.Package.PartExists(target));

    /// <summary>The names of the related parts, also of those the package lacks.</summary>
    internal static IEnumerable<string> RelatedPartNames(WordPackageModel model, string? sourcePart, string[] types) {
        // Asking the package for a relationships part it lacks would add an empty one.
        if (!model.Package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(sourcePart))) yield break;
        OfficeXmlTree relationships = model.Package.GetRelationships(sourcePart);
        for (int child = relationships.FirstChildOf(relationships.Root); child != OfficeXmlTree.NoNode; child = relationships.NextSiblingOf(child)) {
            if (relationships.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
            string? type = relationships.GetAttribute(child, OfficeXmlNamespaces.None, "Type");
            if (type == null || Array.IndexOf(types, OfficeXmlNamespaces.NormalizeRelationshipType(type)) < 0) continue;
            if (string.Equals(relationships.GetAttribute(child, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.Ordinal)) continue;
            string? id = relationships.GetAttribute(child, OfficeXmlNamespaces.None, "Id");
            string? target = id == null ? null : model.Package.GetRelationshipTarget(sourcePart, id);
            if (target != null) yield return target;
        }
    }

    internal static void PrepareForSave(WordPackageModel model) {
        OrderNumbering(model);
        EnsureBodySectionProperties(model);
        EnsureSectionRevisionIds(model);
        PlaceFinalSectionProperties(model);
        NormalizeRelationshipTargets(model, "/");
        NormalizeRelationshipTargets(model, model.MainPartName);
        RepairApplicationVersion(model);
        WordParagraphIdentities.Complete(model);
    }

    /// <summary>
    /// Replaces an application version Word can't read, such as <c>1.0.0</c>: Word refuses to open the whole file for
    /// it. It reads two numbers with a dot between them, each up to 65535, and a file without a version.
    /// </summary>
    private static void RepairApplicationVersion(WordPackageModel model) {
        // Saving a signed document that wasn't changed keeps its signature valid.
        if (model.HasSignatureMarkup && !model.IsChanged) return;
        OfficeXmlNode properties = model.ApplicationPropertiesRoot(create: false);
        if (properties.IsNone) return;
        OfficeXmlNode version = properties.Child(OfficeXmlNamespaces.ExtendedProperties, "AppVersion");
        if (version.IsNone || IsReadableApplicationVersion(version.InnerText)) return;
        version.SetInnerText("16.0000");
        model.MarkChanged();
    }

    private static bool IsReadableApplicationVersion(string version) {
        string[] numbers = version.Trim().Split('.');
        return numbers.Length == 2 && numbers.All(static number =>
            ushort.TryParse(number, System.Globalization.NumberStyles.AllowLeadingSign, System.Globalization.CultureInfo.InvariantCulture, out _));
    }

    /// <summary>
    /// Appends Word's default section properties to a body that has none, so saved files keep the shape 3.x wrote:
    /// Letter paper with Normal margins and a new revision identifier.
    /// </summary>
    internal static void EnsureBodySectionProperties(WordPackageModel model) {
        if (EnsureBodySectionProperties(model.Document, model.Body)) model.MarkChanged();
    }

    internal static bool EnsureBodySectionProperties(OfficeXmlTree document, int body) {
        if (document.FindChild(body, W, "sectPr") != OfficeXmlTree.NoNode) return false;
        int sectPr = document.CreateElement(W, "sectPr");
        document.SetAttribute(sectPr, W, "rsidR", WordHeadersAndFooters.GenerateRsid());
        int pageSize = document.CreateElement(W, "pgSz");
        document.SetAttribute(pageSize, W, "w", "12240");
        document.SetAttribute(pageSize, W, "h", "15840");
        document.SetAttribute(pageSize, W, "code", "1");
        document.Append(sectPr, pageSize);
        int margins = document.CreateElement(W, "pgMar");
        document.SetAttribute(margins, W, "top", "1440");
        document.SetAttribute(margins, W, "right", "1440");
        document.SetAttribute(margins, W, "bottom", "1440");
        document.SetAttribute(margins, W, "left", "1440");
        document.SetAttribute(margins, W, "header", "720");
        document.SetAttribute(margins, W, "footer", "720");
        document.SetAttribute(margins, W, "gutter", "0");
        document.Append(sectPr, margins);
        var bodyNode = new OfficeXmlNode(document, body);
        document.InsertBefore(body, sectPr, WordTableXml.TerminalExtension(bodyNode).Node);
        return true;
    }

    // Each section break without a revision identifier gets one, as 3.x wrote them. After hidden-data removal took
    // them out, the document saves without them.
    private static void EnsureSectionRevisionIds(WordPackageModel model) {
        if (model.RevisionIdentifiersRemoved) return;
        OfficeXmlTree document = model.Document;
        for (int child = document.FirstChildOf(model.Body); child != OfficeXmlTree.NoNode; child = document.NextSiblingOf(child)) {
            if (!document.IsElement(child, W, "p")) continue;
            int properties = document.FindChild(child, W, "pPr");
            if (properties == OfficeXmlTree.NoNode) continue;
            int sectPr = document.FindChild(properties, W, "sectPr");
            if (sectPr == OfficeXmlTree.NoNode || document.TryGetAttribute(sectPr, W, "rsidR", out _)) continue;
            document.SetAttribute(sectPr, W, "rsidR", WordHeadersAndFooters.GenerateRsid());
            model.MarkChanged();
        }
    }

    private static void PlaceFinalSectionProperties(WordPackageModel model) {
        OfficeXmlTree document = model.Document;
        int version = document.Version;
        WordDocument.GetBodyInsertionBoundary(new OfficeXmlNode(document, model.Body));
        if (document.Version != version) model.MarkChanged();
    }

    /// <summary>
    /// Puts picture bullets, abstract numberings and numbering instances in schema order when they are out of it, as
    /// 3.x saved them. Other elements, such as <c>w:numIdMacAtCleanup</c>, stay after them, as Word keeps them.
    /// </summary>
    private static void OrderNumbering(WordPackageModel model) {
        string? part = RelatedParts(model, WordPackageView.NumberingRelationshipType).FirstOrDefault();
        if (part == null) return;
        OfficeXmlTree numbering = model.Package.GetXml(part);
        int root = numbering.Root;
        int previous = 0;
        bool ordered = true;
        for (int child = numbering.FirstChildOf(root); child != OfficeXmlTree.NoNode; child = numbering.NextSiblingOf(child)) {
            if (numbering.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
            int group = NumberingGroup(numbering, child);
            if (group < 0) group = 3;
            if (group < previous) {
                ordered = false;
                break;
            }
            previous = group;
        }
        if (ordered) return;
        var groups = new List<int>[] { new(), new(), new(), new() };
        for (int child = numbering.FirstChildOf(root); child != OfficeXmlTree.NoNode; child = numbering.NextSiblingOf(child)) {
            if (numbering.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
            int group = NumberingGroup(numbering, child);
            groups[group < 0 ? 3 : group].Add(child);
        }
        foreach (List<int> group in groups) {
            foreach (int child in group) {
                numbering.Remove(child);
                numbering.Append(root, child);
            }
        }
        model.MarkChanged();
    }

    private static int NumberingGroup(OfficeXmlTree tree, int node) {
        if (tree.KindOf(node) != OfficeXmlTreeNodeKind.Element || tree.NamespaceOf(node) != W) return -1;
        return tree.LocalNameOf(node) switch {
            "numPicBullet" => 0,
            "abstractNum" => 1,
            "num" => 2,
            _ => -1
        };
    }

    private static void NormalizeRelationshipTargets(WordPackageModel model, string sourcePart) {
        string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(sourcePart);
        if (!model.Package.PartExists(relationshipsPart)) return;
        string prefix = sourcePart.Substring(0, sourcePart.LastIndexOf('/') + 1);
        OfficeXmlTree relationships = model.Package.GetXml(relationshipsPart);
        int root = relationships.Root;
        for (int child = relationships.FirstChildOf(root); child != OfficeXmlTree.NoNode; child = relationships.NextSiblingOf(child)) {
            if (relationships.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
            // An external target is a location outside the package, not a part name.
            if (relationships.AttributeEquals(child, OfficeXmlNamespaces.None, "TargetMode", "External")) continue;
            if (!relationships.TryGetAttribute(child, OfficeXmlNamespaces.None, "Target", out string target)
                || !target.StartsWith(prefix, StringComparison.Ordinal)) continue;
            if (target.EndsWith(".psmdcp", StringComparison.OrdinalIgnoreCase)
                && relationships.AttributeEquals(child, OfficeXmlNamespaces.None, "Type", OfficeOpcPackage.CorePropertiesRelationshipType)) continue;
            if (OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, target) == null) continue;
            relationships.SetAttribute(child, OfficeXmlNamespaces.None, "Target", OfficeOpcPartNames.GetRelativeTarget(sourcePart, target));
            model.MarkChanged();
        }
    }
}
