using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private bool _useSubtypeCloneRelationships;

    // Subtypes opened with older package settings or extended root parts were saved as new packages. The targets
    // and type catalog in those output files use the order in which the relationship graph is copied.
    private static IReadOnlyDictionary<string, OfficeOpcEditablePackage.OutputPart> ApplySubtypeCloneRelationships(
        OfficeOpcEditablePackage package, IReadOnlyDictionary<string, OfficeOpcEditablePackage.OutputPart>? output,
        string mainPart, string? destinationContentType, IReadOnlyList<string>? unreferenced, bool retypeMainAfterClone) {
        var parts = output?.ToDictionary(entry => entry.Key, entry => entry.Value, StringComparer.OrdinalIgnoreCase) ??
            new Dictionary<string, OfficeOpcEditablePackage.OutputPart>(StringComparer.OrdinalIgnoreCase);
        if (unreferenced != null) {
            foreach (string name in unreferenced) parts[name] = default;
        }
        string savedMain = parts.TryGetValue(mainPart, out OfficeOpcEditablePackage.OutputPart renamed)
            ? renamed.Name! : mainPart;
        var seen = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
        var pending = new Stack<string?>();
        pending.Push(null);
        bool hasRelationships = false;
        var defaults = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var overrides = new List<(string Part, string Type)>();

        while (pending.Count > 0) {
            string? owner = pending.Pop();
            if (owner != null) {
                if (!seen.Add(PartIdentity(owner)) || !TryOutputName(owner, out string? saved)) continue;
                string? type = owner == mainPart && !retypeMainAfterClone && destinationContentType != null
                    ? destinationContentType : package.GetContentType(owner);
                if (type != null) RecordContentType(saved!, type);
            }

            string relationshipName = OfficeOpcPartNames.GetRelationshipsPartName(owner);
            if (!package.PartExists(relationshipName) || !TryOutputName(relationshipName, out string? savedRelationships)) continue;
            OfficeXmlTree relationships = parts.TryGetValue(relationshipName, out OfficeOpcEditablePackage.OutputPart changed)
                && changed.Tree != null ? changed.Tree : CopyPackageTree(package, relationshipName);
            const int ns = OfficeXmlNamespaces.PackageRelationships, attr = OfficeXmlNamespaces.None;
            var targets = new List<string>();
            int movedMain = OfficeXmlTree.NoNode;
            for (int edge = relationships.FindChild(relationships.Root, ns, "Relationship"); edge != OfficeXmlTree.NoNode;
                 edge = relationships.FindNextSibling(edge, ns, "Relationship")) {
                string? type = relationships.GetAttribute(edge, attr, "Type");
                if (type == PowerPointPartRef.HyperlinkRelationshipType ||
                    relationships.GetAttribute(edge, attr, "TargetMode") == "External") continue;
                string? target = OfficeOpcPartNames.ResolveRelationshipTarget(relationshipName, relationships.GetAttribute(edge, attr, "Target"));
                if (target == null) continue;
                string? sourcePart = target == savedMain ? mainPart : package.GetPartName(target);
                if (sourcePart == null || !TryOutputName(sourcePart, out string? savedTarget)) continue;
                targets.Add(sourcePart);
                relationships.SetAttribute(edge, attr, "Target", savedTarget!);
                if (owner == null && destinationContentType != null &&
                    OfficeXmlNamespaces.NormalizeRelationshipType(type ?? string.Empty) == OfficeOpcPackage.OfficeDocumentRelationshipType) {
                    movedMain = edge;
                }
            }

            if (movedMain != OfficeXmlTree.NoNode && movedMain != relationships.LastChildOf(relationships.Root)) {
                relationships.RemoveKeepingAdjacentMarkup(movedMain);
                relationships.InsertAfterAdjacentMarkup(relationships.Root, movedMain, OfficeXmlTree.NoNode);
            }
            for (int index = targets.Count - 1; index >= 0; index--) pending.Push(targets[index]);
            hasRelationships = true;
            parts[relationshipName] = new OfficeOpcEditablePackage.OutputPart(savedRelationships, relationships);
        }

        if (hasRelationships) defaults["rels"] = OfficeOpcEditablePackage.RelationshipContentType;
        if (retypeMainAfterClone && destinationContentType != null) {
            // The inferred subtype changes after copying the package, leaving the original extension default in place.
            overrides.RemoveAll(entry => entry.Part == savedMain);
            overrides.Add((savedMain, destinationContentType));
        }
        const int contentTypes = OfficeXmlNamespaces.ContentTypes;
        OfficeXmlTree catalog = OfficeXmlTree.Create(package.Namespaces, contentTypes, "Types");
        foreach ((string extension, string type) in defaults) {
            WriteContentType("Default", "Extension", extension, type);
        }
        foreach ((string part, string type) in overrides) {
            WriteContentType("Override", "PartName", part, type);
        }
        parts[OfficeOpcEditablePackage.ContentTypesPartName] =
            new OfficeOpcEditablePackage.OutputPart(OfficeOpcEditablePackage.ContentTypesPartName, catalog);
        return parts;

        bool TryOutputName(string original, out string? saved) {
            saved = parts.TryGetValue(original, out OfficeOpcEditablePackage.OutputPart projected) ? projected.Name : original;
            return saved != null;
        }

        void RecordContentType(string part, string type) {
            string extension = Path.GetExtension(part).TrimStart('.');
            if (extension.Length != 0) {
                if (!defaults.TryGetValue(extension, out string? existing)) {
                    defaults.Add(extension, type);
                    return;
                }
                if (type == existing) return;
            }
            overrides.Add((part, type));
        }

        void WriteContentType(string element, string key, string value, string type) {
            int node = Append(catalog, catalog.Root, contentTypes, element);
            catalog.SetAttribute(node, OfficeXmlNamespaces.None, key, value);
            catalog.SetAttribute(node, OfficeXmlNamespaces.None, "ContentType", type);
        }
    }
}
