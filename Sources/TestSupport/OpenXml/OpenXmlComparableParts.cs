using System.IO.Compression;
using System.Xml.Linq;

namespace OfficeIMO.TestSupport;

/// <summary>
/// Reads the XML parts of two Open XML packages in a form that compares equal when both packages hold the same content
/// and the same relationship bindings, even though relationship ids are random and relationship order is arbitrary.
/// </summary>
internal static class OpenXmlComparableParts {
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>
    /// Returns the package's XML parts by path, without docProps (timestamps). Each relationship gets an id numbered by its
    /// type, target and target mode, shared by relationships that agree on all three, and every reference to it in the owning
    /// part is rewritten to that id, so a reference that points at a different target still compares as different.
    /// </summary>
    /// <param name="package">The saved package.</param>
    /// <param name="scrub">Removes other values that differ between two writes, such as revision ids.</param>
    internal static Dictionary<string, string> Read(byte[] package, Action<XDocument>? scrub = null) {
        var documents = new Dictionary<string, XDocument>(StringComparer.Ordinal);
        using (var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read)) {
            foreach (ZipArchiveEntry entry in archive.Entries) {
                if (!entry.FullName.EndsWith(".xml", StringComparison.Ordinal) && !entry.FullName.EndsWith(".rels", StringComparison.Ordinal)) continue;
                if (entry.FullName.StartsWith("docProps/", StringComparison.Ordinal)) continue;
                using Stream stream = entry.Open();
                documents[entry.FullName] = XDocument.Load(stream);
            }
        }

        foreach (KeyValuePair<string, XDocument> rels in documents.Where(d => d.Key.EndsWith(".rels", StringComparison.Ordinal)).ToList()) {
            if (rels.Value.Root is not { } root) continue;
            List<XElement> ordered = root.Elements()
                .OrderBy(e => (string?)e.Attribute("Type"), StringComparer.Ordinal)
                .ThenBy(e => (string?)e.Attribute("Target"), StringComparer.Ordinal)
                .ThenBy(e => (string?)e.Attribute("TargetMode"), StringComparer.Ordinal)
                .ToList();
            // Relationships with the same type, target and mode are interchangeable (repeated hyperlinks to one URL), so
            // they share one canonical id; their count still has to match.
            var ids = new Dictionary<string, string>(StringComparer.Ordinal);
            var canonicalIds = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (XElement relationship in ordered) {
                if (relationship.Attribute("Id") is not { } id) continue;
                string key = (string?)relationship.Attribute("Type") + "\n" + (string?)relationship.Attribute("Target") + "\n" + (string?)relationship.Attribute("TargetMode");
                if (!canonicalIds.TryGetValue(key, out string? canonical)) {
                    canonical = "rel" + (canonicalIds.Count + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
                    canonicalIds[key] = canonical;
                }
                ids[id.Value] = canonical;
                id.Value = canonical;
            }
            root.ReplaceNodes(ordered);
            if (documents.TryGetValue(OwnerOf(rels.Key), out XDocument? owner)) {
                foreach (XAttribute reference in owner.Descendants().Attributes().Where(a => a.Name.Namespace == Relationships)) {
                    if (ids.TryGetValue(reference.Value, out string? canonical)) reference.Value = canonical;
                }
            }
        }

        var parts = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (KeyValuePair<string, XDocument> document in documents) {
            scrub?.Invoke(document.Value);
            parts[document.Key] = document.Value.ToString(SaveOptions.DisableFormatting);
        }
        return parts;
    }

    /// <summary>Asserts both packages have the same parts with the same normalized content.</summary>
    internal static void AssertSame(byte[] expected, byte[] actual, Action<XDocument>? scrub = null) {
        Dictionary<string, string> left = Read(expected, scrub);
        Dictionary<string, string> right = Read(actual, scrub);
        Xunit.Assert.Equal(left.Keys.OrderBy(k => k, StringComparer.Ordinal), right.Keys.OrderBy(k => k, StringComparer.Ordinal));
        foreach (KeyValuePair<string, string> part in left) {
            Xunit.Assert.True(part.Value == right[part.Key], $"Part {part.Key} differs.\nExpected: {part.Value}\nActual: {right[part.Key]}");
        }
    }

    // word/_rels/document.xml.rels belongs to word/document.xml; _rels/.rels belongs to the package and has no owner part.
    private static string OwnerOf(string relsPath) {
        int slash = relsPath.LastIndexOf("_rels/", StringComparison.Ordinal);
        string folder = relsPath.Substring(0, slash);
        string name = relsPath.Substring(slash + "_rels/".Length);
        return folder + name.Substring(0, name.Length - ".rels".Length);
    }
}
