using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>Reads and writes the standalone XML representation of an OPC package.</summary>
internal static class WordFlatOpc {
    private static readonly XNamespace PackageNamespace = "http://schemas.microsoft.com/office/2006/xmlPackage";

    internal static XDocument Export(Stream source) {
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source, leaveOpen: true);
        var flat = new XElement(PackageNamespace + "package", new XAttribute(XNamespace.Xmlns + "pkg", PackageNamespace.NamespaceName));
        HashSet<string> alternateChunks = FindAlternateChunks(package);
        foreach (string name in package.PartNames.OrderBy(PartOrder).ThenBy(name => name, StringComparer.Ordinal)) {
            if (string.Equals(name, OfficeOpcEditablePackage.ContentTypesPartName, StringComparison.OrdinalIgnoreCase)) continue;
            string contentType = package.GetContentType(name) ?? throw new InvalidDataException($"The Word package part '{name}' has no content type.");
            var part = new XElement(PackageNamespace + "part", new XAttribute(PackageNamespace + "name", name),
                new XAttribute(PackageNamespace + "contentType", contentType));
            using OfficePooledBytes bytes = package.ReadPart(name);
            // SVG images may have a document type declaration and must round-trip as their original image bytes.
            if (IsXml(contentType) && !contentType.Equals("image/svg+xml", StringComparison.OrdinalIgnoreCase)
                && !alternateChunks.Contains(name)) {
                using var input = new MemoryStream(bytes.Array, 0, bytes.Length, writable: false);
                using XmlReader reader = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
                XElement payload = XDocument.Load(reader).Root ?? throw new InvalidDataException($"The Word XML part '{name}' has no document element.");
                part.Add(new XElement(PackageNamespace + "xmlData", payload));
            } else {
                part.Add(new XAttribute(PackageNamespace + "compression", "store"));
                string text = Convert.ToBase64String(bytes.Array, 0, bytes.Length, Base64FormattingOptions.InsertLineBreaks);
                part.Add(new XElement(PackageNamespace + "binaryData", text));
            }
            flat.Add(part);
        }

        return new XDocument(new XDeclaration("1.0", "utf-8", "yes"),
            new XProcessingInstruction("mso-application", "progid=\"Word.Document\""), flat);
    }

    /// <summary>Writes the parts of a Flat OPC document that has passed its name, size and relationship checks.</summary>
    internal static void ImportValidated(XElement root, Stream destination, CancellationToken cancellationToken) {
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Create();
        var defaults = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        const int typesNamespace = OfficeXmlNamespaces.ContentTypes;
        OfficeXmlTree types = package.ContentTypes;
        var typesRoot = new OfficeXmlNode(types, types.Root);
        typesRoot.RemoveChildren(typesNamespace, "Default");
        foreach (XElement part in root.Elements(PackageNamespace + "part")) {
            cancellationToken.ThrowIfCancellationRequested();
            string name = (string)part.Attribute(PackageNamespace + "name")!;
            string contentType = (string)part.Attribute(PackageNamespace + "contentType")!;
            XElement payload = part.Elements().Single();
            string extension = string.Equals(name, "/_rels/.rels", StringComparison.OrdinalIgnoreCase)
                ? "rels"
                : Path.GetExtension(name).TrimStart('.');
            string? storedOverride = contentType;
            if (extension.Length != 0) {
                if (!defaults.TryGetValue(extension, out string? defaultType)) {
                    OfficeXmlNode entry = typesRoot.CreateElement(typesNamespace, "Default");
                    entry.SetAttribute("Extension", extension);
                    entry.SetAttribute("ContentType", contentType);
                    typesRoot.InsertBefore(entry, typesRoot.Child(typesNamespace, "Override"));
                    defaults.Add(extension, defaultType = contentType);
                }
                if (defaultType == contentType) storedOverride = null;
            }
            if (payload.Name == PackageNamespace + "xmlData") {
                XElement element = payload.Elements().Single();
                package.CreateStreamedPart(name, storedOverride, output => {
                    cancellationToken.ThrowIfCancellationRequested();
                    new XDocument(new XElement(element)).Save(output, SaveOptions.DisableFormatting);
                });
            } else {
                byte[] bytes;
                try {
                    bytes = Convert.FromBase64String(payload.Value);
                } catch (FormatException error) {
                    throw new InvalidDataException("Flat OPC contains an invalid base64 payload.", error);
                }
                package.CreateBinaryPart(name, storedOverride, bytes);
            }
        }
        package.Save(destination);
    }

    private static HashSet<string> FindAlternateChunks(OfficeOpcEditablePackage package) {
        const string chunk = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "aFChunk";
        const int relationships = OfficeXmlNamespaces.PackageRelationships;
        var targets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string name in package.PartNames) {
            if (!name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) ||
                package.GetContentType(name) != OfficeOpcEditablePackage.RelationshipContentType) continue;
            using OfficePooledBytes bytes = package.ReadPart(name);
            OfficeXmlTree tree = OfficeXmlTree.Parse(bytes.Array, bytes.Length, package.Namespaces);
            var root = new OfficeXmlNode(tree, tree.Root);
            foreach (OfficeXmlNode relationship in root.Children(relationships, "Relationship")) {
                string? type = relationship.Attribute("Type");
                if (type == null || OfficeXmlNamespaces.NormalizeRelationshipType(type) != chunk ||
                    relationship.Attribute("TargetMode") == "External") continue;
                string? target = OfficeOpcPartNames.ResolveRelationshipTarget(name, relationship.Attribute("Target"));
                if (target != null) targets.Add(target);
            }
        }
        return targets;
    }

    private static int PartOrder(string name) {
        if (string.Equals(name, "/_rels/.rels", StringComparison.OrdinalIgnoreCase)) return 2;
        return name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
    }

    private static bool IsXml(string type) => type.EndsWith("+xml", StringComparison.OrdinalIgnoreCase)
        || type.EndsWith("/xml", StringComparison.OrdinalIgnoreCase);
}
