using System.Xml.Linq;
using System.Xml;
using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Visio;

public partial class VisioDocument {
    private long _loadedForeignBytes;
    private int _loadedForeignCount;
    private void CaptureForeignResources(VisioPackagePart owner, XDocument xml, IList<VisioForeignResource> resources) {
        XNamespace ns = VisioNamespace, relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var aliases = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (XElement foreign in xml.Descendants(ns + "ForeignData")) {
            XElement? rel = foreign.Element(ns + "Rel");
            string? id = (string?)rel?.Attribute(relNs + "id");
            if (id == null) continue;
            if (aliases.TryGetValue(id, out string? alias)) { rel!.SetAttributeValue(relNs + "id", alias); continue; }
            OfficeOpcRelationship relationship = owner.GetRelationship(id);
            if (relationship.IsExternal) throw new NotSupportedException("External Visio foreign content is not loaded.");
            string type = relationship.Type;
            bool image = type.EndsWith("/image", StringComparison.Ordinal);
            // An embedded Office document is a package of its own; other embedded objects are OLE storages.
            if (!image && !type.EndsWith("/oleObject", StringComparison.Ordinal) && !type.EndsWith("/package", StringComparison.Ordinal))
                throw new NotSupportedException("Unsupported Visio foreign content relationship: " + type);
            VisioPackagePart part = owner.Package.GetTargetPart(relationship);
            VisioForeignResource resource = ReadForeignResource(part, type);
            OfficeOpcRelationship[] dependents = part.GetRelationships().ToArray();
            if (dependents.Length != 0) {
                VisioPackagePart? preview = !image && dependents.Length == 1 && !dependents[0].IsExternal && dependents[0].Type.EndsWith("/image", StringComparison.Ordinal)
                    ? owner.Package.GetTargetPart(dependents[0]) : null;
                if (preview == null || preview.GetRelationships().Any()) throw new NotSupportedException("Foreign content with dependent package parts is outside the preservation profile.");
                resource.Preview = ReadForeignResource(preview, dependents[0].Type);
                resource.Preview.RelationshipId = dependents[0].Id;
            }
            // Content-addressed IDs remain collision-free when callers move shapes between
            // independently loaded documents, without changing IDs on every save.
            using var hash = SHA256.Create();
            string Hash(byte[] value) => BitConverter.ToString(hash.ComputeHash(value)).Replace("-", "");
            string identity = type + "\n" + part.ContentType;
            if (!image) identity += "\n" + resource.Extension;
            if (resource.Preview != null) identity += "\n" + resource.Preview.RelationshipId + "\n" + resource.Preview.ContentType + "\n" + Hash(resource.Preview.Bytes);
            string remapped = resource.RelationshipId = "rIdForeign" + Hash(resource.Bytes) + Hash(Encoding.UTF8.GetBytes(identity));
            resources.Add(resource);
            aliases.Add(id, remapped); rel!.SetAttributeValue(relNs + "id", remapped);
        }
    }

    private VisioForeignResource ReadForeignResource(VisioPackagePart part, string type) {
        if (++_loadedForeignCount > 1024) throw new InvalidDataException("Visio foreign content exceeds 1024 resources.");
        if (_loadedForeignBytes >= 128L * 1024 * 1024) throw new InvalidDataException("Visio foreign content exceeds 128 MiB.");
        using Stream stream = part.OpenRead();
        byte[] data = OfficeStreamReader.ReadAllBytes(stream, Math.Min(64L * 1024 * 1024, 128L * 1024 * 1024 - _loadedForeignBytes));
        _loadedForeignBytes += data.LongLength;
        _loadedForeignParts.Add(part.Name);
        string extension = type.EndsWith("/image", StringComparison.Ordinal) ? string.Empty : Path.GetExtension(part.Name);
        return new VisioForeignResource { RelationshipType = type, ContentType = part.ContentType, Extension = extension.Length > 1 ? extension : ".bin", Bytes = data };
    }

    private static void BindForeignResources(VisioShape shape, IReadOnlyCollection<VisioForeignResource> resources) {
        var ids = ForeignRelationshipIds(shape.PreservedShapeChildren.Where(entry => entry.RawElement != null).Select(entry => entry.RawElement!));
        shape.ForeignResources.AddRange(resources.Where(resource => ids.Contains(resource.RelationshipId)));
        foreach (VisioShape child in shape.Children) BindForeignResources(child, resources);
    }

    private static IEnumerable<VisioForeignResource> ShapeForeignResources(IEnumerable<VisioShape> shapes) {
        foreach (VisioShape shape in shapes) {
            foreach (VisioForeignResource resource in shape.ForeignResources) yield return resource;
            foreach (VisioForeignResource resource in ShapeForeignResources(shape.Children)) yield return resource;
        }
    }

    private static HashSet<string> ForeignRelationshipIds(IEnumerable<XElement> roots) {
        XNamespace ns = VisioNamespace, relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        return new HashSet<string>(roots.SelectMany(root => root.DescendantsAndSelf(ns + "ForeignData"))
            .Elements(ns + "Rel").Attributes(relNs + "id").Select(attribute => attribute.Value), StringComparer.Ordinal);
    }

    private static void WriteForeignResources(VisioPackagePart owner, IEnumerable<VisioForeignResource> resources) {
        var available = resources.GroupBy(resource => resource.RelationshipId, StringComparer.Ordinal).ToDictionary(group => group.Key, group => group.First(), StringComparer.Ordinal);
        if (available.Count == 0) return;
        // Filter against the actual saved shape tree, including opaque preserved XML.
        XDocument content = LoadPackageXml(owner, "Saved Visio foreign-content references");
        var referenced = ForeignRelationshipIds(content.Elements());
        int index = 1;
        foreach (string id in referenced) {
            if (!available.TryGetValue(id, out VisioForeignResource? resource))
                throw new InvalidDataException("Foreign content resource is unavailable: " + id);
            VisioPackagePart part = WritePart(resource);
            owner.CreateRelationship(resource.RelationshipType, OfficeOpcPartNames.GetRelativeTarget(owner.Name, part.Name), resource.RelationshipId);
            if (resource.Preview is not VisioForeignResource preview) continue;
            part.CreateRelationship(preview.RelationshipType, OfficeOpcPartNames.GetRelativeTarget(part.Name, WritePart(preview).Name), preview.RelationshipId);
        }

        VisioPackagePart WritePart(VisioForeignResource resource) {
            string directory = resource.RelationshipType.EndsWith("/image", StringComparison.Ordinal) ? "media" : "embeddings";
            string target;
            do { target = "/visio/" + directory + "/foreign" + index++.ToString(System.Globalization.CultureInfo.InvariantCulture) + resource.Extension; }
            while (owner.Package.PartExists(target));
            VisioPackagePart part = owner.Package.CreatePart(target, resource.ContentType);
            using Stream stream = part.OpenWrite();
            stream.Write(resource.Bytes, 0, resource.Bytes.Length);
            return part;
        }
    }
}
