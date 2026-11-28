using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.OpenXml;

internal sealed partial class WordPartView {
    internal string CopyImagePart(WordPartView source, string contentType) {
        if (SdkPart is OpenXmlPart sdk && source.SdkPart is ImagePart sourceImage)
            return Added(sdk.GetIdOfPart(sdk.AddPart(sourceImage)));

        if (Package.IsSdk) {
            using Stream sourceContent = source.OpenRead();
            return AddImagePart(contentType, sourceContent);
        }

        OfficeOpcEditablePackage package = Package.OwnedPackage;
        string target;
        if (!source.Package.IsSdk && ReferenceEquals(package, source.Package.OwnedPackage)) {
            target = source.PartName;
            foreach (WordPartRelationship existing in Relationships) {
                if (!existing.IsExternal && existing.Type == WordPackageView.ImageRelationshipType &&
                    string.Equals(existing.Target, target, StringComparison.OrdinalIgnoreCase)) return existing.Id;
            }
        } else {
            string extension = Path.GetExtension(source.PartName);
            target = "/media/image" + extension;
            for (int suffix = 2; package.PartExists(target); suffix++)
                target = "/media/image" + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture) + extension;
            using Stream sourceContent = source.OpenRead();
            package.CreateBinaryPart(target, contentType, OfficeStreamReader.ReadRemainingBytes(sourceContent));
        }
        string id = package.AddRelationship(PartName, WordPackageView.ImageRelationshipType, target,
            id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
        Package.Document?._ownedModel?.MarkChanged();
        return Added(id);
    }

    internal bool RemoveImageRelationship(string id) {
        WordPartRelationship image = Relationships.FirstOrDefault(relationship => relationship.Id == id &&
            relationship.Type == WordPackageView.ImageRelationshipType);
        if (image.Target == null) return false;
        if (SdkPart is OpenXmlPart sdk) {
            if (!image.IsExternal) {
                if (!sdk.DeletePart(id)) return false;
            } else {
                ExternalRelationship? link = sdk.ExternalRelationships.FirstOrDefault(relationship => relationship.Id == id);
                if (link == null) return false;
                sdk.DeleteExternalRelationship(link);
            }
        } else {
            OfficeOpcEditablePackage package = Package.OwnedPackage;
            OfficeXmlTree rels = package.GetRelationships(PartName);
            var root = new OfficeXmlNode(rels, rels.Root);
            OfficeXmlNode relationship = root.Elements(OfficeXmlNamespaces.PackageRelationships, "Relationship")
                .FirstOrDefault(candidate => candidate.Attribute("Id") == id);
            if (relationship.IsNone) return false;
            relationship.Remove();
            if (!image.IsExternal && !HasIncomingRelationship(package, image.Target)) package.DeletePart(image.Target);
            Package.Document?._ownedModel?.MarkChanged();
        }
        Added(id);
        return true;
    }

    private static bool HasIncomingRelationship(OfficeOpcEditablePackage package, string target) {
        string identity = OfficeOpcPackage.GetPartIdentity(target);
        foreach (string path in package.PartNames) {
            if (!path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
            string? directory = OfficeOpcPartNames.GetRelationshipSourceDirectory(path);
            OfficeXmlTree tree = package.GetXml(path);
            var root = new OfficeXmlNode(tree, tree.Root);
            foreach (OfficeXmlNode relationship in root.Elements(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (string.Equals(relationship.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                string? resolved = OfficeOpcPartNames.ResolveRelationshipTargetFrom(directory, relationship.Attribute("Target"));
                if (resolved != null && string.Equals(identity, OfficeOpcPackage.GetPartIdentity(resolved), StringComparison.OrdinalIgnoreCase))
                    return true;
            }
        }
        return false;
    }
}
