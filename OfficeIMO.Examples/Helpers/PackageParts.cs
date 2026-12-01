using System.IO.Compression;
using System.Xml.Linq;

namespace OfficeIMO.Examples.Utils {
    /// <summary>
    /// Adds raw parts to a saved package. The examples use it to plant content that OfficeIMO reads but does not author,
    /// such as ActiveX controls or signature metadata, so the inspection APIs have something to report.
    /// </summary>
    internal static class PackageParts {
        private static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
        private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";

        /// <summary>
        /// Adds <paramref name="partName"/> with a relationship from <paramref name="sourcePartName"/>, or from the package
        /// when it is null, and returns the new relationship id.
        /// </summary>
        internal static string AddPart(string packagePath, string? sourcePartName, string relationshipType, string partName,
            string contentType, byte[] content) {
            using ZipArchive archive = ZipFile.Open(packagePath, ZipArchiveMode.Update);
            return AddPart(archive, sourcePartName, relationshipType, partName, contentType, content);
        }

        internal static string AddPart(ZipArchive archive, string? sourcePartName, string relationshipType, string partName,
            string contentType, byte[] content) {
            WriteEntry(archive, partName, content);

            XDocument types = ReadXml(archive, "/[Content_Types].xml") ?? throw new InvalidDataException("The package has no content types.");
            types.Root!.Elements(ContentTypes + "Override")
                .Where(element => string.Equals((string?)element.Attribute("PartName"), partName, StringComparison.OrdinalIgnoreCase))
                .Remove();
            types.Root.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", partName), new XAttribute("ContentType", contentType)));
            WriteXml(archive, "/[Content_Types].xml", types);

            string relationshipsPart = RelationshipsPartName(sourcePartName);
            XDocument relationships = ReadXml(archive, relationshipsPart) ?? new XDocument(new XElement(Relationships + "Relationships"));
            var ids = new HashSet<string>(relationships.Root!.Elements(Relationships + "Relationship")
                .Select(element => (string?)element.Attribute("Id") ?? string.Empty), StringComparer.Ordinal);
            int next = 1;
            while (ids.Contains("rIdExample" + next)) next++;
            string id = "rIdExample" + next;
            relationships.Root.Add(new XElement(Relationships + "Relationship",
                new XAttribute("Id", id), new XAttribute("Type", relationshipType), new XAttribute("Target", partName)));
            WriteXml(archive, relationshipsPart, relationships);
            return id;
        }

        internal static XDocument? ReadXml(ZipArchive archive, string partName) {
            ZipArchiveEntry? entry = archive.GetEntry(partName.TrimStart('/'));
            if (entry == null) return null;
            using Stream stream = entry.Open();
            return XDocument.Load(stream);
        }

        internal static void WriteXml(ZipArchive archive, string partName, XDocument document) {
            using var buffer = new MemoryStream();
            document.Save(buffer);
            WriteEntry(archive, partName, buffer.ToArray());
        }

        private static void WriteEntry(ZipArchive archive, string partName, byte[] content) {
            string entryName = partName.TrimStart('/');
            archive.GetEntry(entryName)?.Delete();
            using Stream stream = archive.CreateEntry(entryName).Open();
            stream.Write(content, 0, content.Length);
        }

        private static string RelationshipsPartName(string? sourcePartName) {
            if (sourcePartName == null) return "/_rels/.rels";
            int slash = sourcePartName.LastIndexOf('/');
            return sourcePartName.Substring(0, slash + 1) + "_rels/" + sourcePartName.Substring(slash + 1) + ".rels";
        }
    }
}
