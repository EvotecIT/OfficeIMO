using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader;
using OfficeIMO.Word;

namespace OfficeIMO.RealWorldCorpus;

/// <summary>
/// Loads a package into its OfficeIMO editor, saves it without changes and compares the saved package with the input:
/// parts and content types and relationships through System.IO.Packaging, binary parts by hash, and, part by part,
/// the markup an editor most easily loses: elements in each namespace, <c>mc:AlternateContent</c>, <c>extLst</c>
/// extensions by URI and custom XML. The input is the reference.
/// </summary>
internal static class OpenXmlSaveRoundTripLane {
    internal const string Name = "save-round-trip";

    private const string MarkupCompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    public static CorpusOpenXmlLane Compare(byte[] snapshot, string sourceName, ReaderInputKind family,
        Func<byte[], OpenXmlPackageView> readView, Func<Exception, string> typeName, Func<Exception, string?> message) {
        var lane = new CorpusOpenXmlLane { Name = Name };
        OpenXmlPackageView? expected = null;
        PackageInventory? expectedInventory = null;
        try {
            expected = readView(snapshot);
            expectedInventory = PackageInventory.Read(snapshot);
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            // The input itself can't be inventoried, so there is no reference to compare a save with.
            expected = null;
            lane.SdkException = typeName(exception);
            lane.SdkExceptionMessage = message(exception);
        }

        byte[]? saved = null;
        try {
            saved = SaveUnchanged(snapshot, Path.GetExtension(sourceName), family);
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            lane.OurException = typeName(exception);
            lane.OurExceptionMessage = message(exception);
        }
        if (expected == null || saved == null) {
            lane.Outcome = expected != null ? CorpusOpenXmlOutcomes.OurError
                : saved != null ? CorpusOpenXmlOutcomes.SdkError : CorpusOpenXmlOutcomes.BothReject;
            return lane;
        }

        OpenXmlPackageView actual;
        PackageInventory actualInventory;
        try {
            actual = readView(saved);
            actualInventory = PackageInventory.Read(saved);
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            // The input opened and OfficeIMO wrote something System.IO.Packaging cannot read back.
            lane.OurException = "saved-package-unreadable:" + typeName(exception);
            lane.OurExceptionMessage = message(exception);
            lane.Outcome = CorpusOpenXmlOutcomes.OurError;
            return lane;
        }

        List<CorpusOpenXmlDifference> differences = expected.Compare(actual);
        differences.AddRange(expectedInventory!.Compare(actualInventory));
        lane.ExpectedCount = expected.Count;
        lane.ActualCount = actual.Count;
        lane.Outcome = differences.Count == 0 ? CorpusOpenXmlOutcomes.Match : CorpusOpenXmlOutcomes.Mismatch;
        lane.DifferenceCount = differences.Count;
        lane.Classes = differences.Select(difference => difference.Class).Distinct(StringComparer.Ordinal).OrderBy(name => name, StringComparer.Ordinal).ToArray();
        lane.Differences = differences.Take(5).ToArray();
        return lane;
    }

    // An editable load of the file and a save to a new file with the same extension: what a caller does to open a
    // file and write it back. The extension keeps the package's kind (macro-enabled, template, slide show).
    internal static byte[] SaveUnchanged(byte[] snapshot, string extension, ReaderInputKind family) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-corpus-save-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string input = Path.Combine(directory, "input" + extension);
            string output = Path.Combine(directory, "output" + extension);
            File.WriteAllBytes(input, snapshot);
            switch (family) {
                case ReaderInputKind.Word:
                    using (WordDocument document = WordDocument.Load(input)) document.Save(output);
                    break;
                case ReaderInputKind.Excel:
                    using (ExcelDocument document = ExcelDocument.Load(input)) document.Save(output);
                    break;
                case ReaderInputKind.PowerPoint:
                    using (PowerPointDocument document = PowerPointDocument.Load(input)) document.Save(output);
                    break;
                default:
                    throw new NotSupportedException("The save round trip covers Word, Excel and PowerPoint packages.");
            }
            return File.ReadAllBytes(output);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    /// <summary>
    /// What a package holds that a save should keep: a hash of each binary part, and for each XML part the number of
    /// elements in each namespace, <c>mc:AlternateContent</c> blocks, <c>extLst</c> extensions by URI and custom XML elements.
    /// </summary>
    internal sealed class PackageInventory {
        private readonly SortedDictionary<string, string> _binaryHashes = new(StringComparer.Ordinal);
        private readonly SortedDictionary<string, int> _markup = new(StringComparer.Ordinal);

        internal static PackageInventory Read(byte[] package) {
            var inventory = new PackageInventory();
            using var stream = new MemoryStream(package, writable: false);
            using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
            foreach (ZipArchiveEntry entry in archive.Entries) {
                string name = entry.FullName.Replace('\\', '/');
                if (name.Length == 0 || name.EndsWith('/') || string.Equals(name, "[Content_Types].xml", StringComparison.OrdinalIgnoreCase)) continue;
                string part = OpenXmlPackageView.Identity("/" + name);
                if (OpenXmlPackageView.IsRelationshipsPart(part)) continue;
                if (!IsXmlPart(name)) {
                    using Stream binary = entry.Open();
                    inventory._binaryHashes[part] = Convert.ToHexString(SHA256.HashData(binary));
                    continue;
                }
                byte[] content;
                using (Stream entryStream = entry.Open()) {
                    using var buffer = new MemoryStream();
                    entryStream.CopyTo(buffer);
                    content = buffer.ToArray();
                }
                // Markup a strict reader rejects compares by its bytes.
                if (!inventory.TryAddMarkup(part, content)) inventory._binaryHashes[part] = Convert.ToHexString(SHA256.HashData(content));
            }
            return inventory;
        }

        private static bool IsXmlPart(string name) =>
            name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".vml", StringComparison.OrdinalIgnoreCase);

        // Counts the part's markup, or returns false, adding nothing, when a strict reader rejects it.
        private bool TryAddMarkup(string part, byte[] content) {
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true, IgnoreWhitespace = true };
            var counts = new Dictionary<string, int>(StringComparer.Ordinal);
            void Count(string key) => counts[key] = counts.TryGetValue(key, out int count) ? count + 1 : 1;
            try {
                using XmlReader reader = XmlReader.Create(new MemoryStream(content, writable: false), settings);
                while (reader.Read()) {
                    if (reader.NodeType != XmlNodeType.Element) continue;
                    Count("ns " + TransitionalNamespace(reader.NamespaceURI));
                    if (reader.LocalName == "AlternateContent" && reader.NamespaceURI == MarkupCompatibilityNamespace) Count("mc:AlternateContent");
                    else if (reader.LocalName == "extLst") Count("extLst");
                    else if (reader.LocalName == "ext" && reader.GetAttribute("uri") is { } uri) Count("ext " + uri);
                    else if (reader.LocalName is "customXml" or "customXmlPr") Count(reader.LocalName);
                }
            } catch (XmlException) {
                return false;
            }
            foreach ((string key, int count) in counts) _markup[part + "\n" + key] = count;
            return true;
        }

        // A Strict package is saved in its Transitional form, so namespaces compare in their Transitional spelling.
        private static string TransitionalNamespace(string uri) =>
#if OFFICEIMO_OWNED_OPENXML
            OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.TryGetKnownId(uri, out int id) &&
            OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.KnownUri(id) is { } transitional ? transitional : uri;
#else
            uri;
#endif

        private void Add(string part, string key) {
            string full = part + "\n" + key;
            _markup[full] = _markup.TryGetValue(full, out int count) ? count + 1 : 1;
        }

        internal List<CorpusOpenXmlDifference> Compare(PackageInventory actual) {
            var differences = new List<CorpusOpenXmlDifference>();
            foreach ((string part, string hash) in _binaryHashes) {
                if (actual._binaryHashes.TryGetValue(part, out string? other)) {
                    if (!string.Equals(hash, other, StringComparison.Ordinal)) differences.Add(new CorpusOpenXmlDifference { Class = "binary-part-changed", Subject = part });
                } else if (actual._markup.Keys.Any(key => key.StartsWith(part + "\n", StringComparison.Ordinal))) {
                    // Markup a strict reader rejected in the input and accepts after the save.
                    differences.Add(new CorpusOpenXmlDifference { Class = "unparsed-part-rewritten", Subject = part });
                }
            }
            foreach (string part in actual._binaryHashes.Keys) {
                if (!_binaryHashes.ContainsKey(part) && _markup.Keys.Any(key => key.StartsWith(part + "\n", StringComparison.Ordinal))) {
                    differences.Add(new CorpusOpenXmlDifference { Class = "part-unparsable-after-save", Subject = part });
                }
            }
            foreach ((string key, int count) in _markup) {
                actual._markup.TryGetValue(key, out int other);
                if (other == count) continue;
                string[] pieces = key.Split('\n');
                differences.Add(new CorpusOpenXmlDifference {
                    Class = MarkupClass(pieces[1], other < count),
                    Subject = pieces[0] + " " + pieces[1],
                    ExpectedLength = count,
                    ActualLength = other
                });
            }
            foreach ((string key, int count) in actual._markup) {
                if (_markup.ContainsKey(key)) continue;
                string[] pieces = key.Split('\n');
                // Elements a save adds to a part are reported only when the part existed before.
                if (!_markup.Keys.Any(existing => existing.StartsWith(pieces[0] + "\n", StringComparison.Ordinal))) continue;
                differences.Add(new CorpusOpenXmlDifference {
                    Class = MarkupClass(pieces[1], lost: false),
                    Subject = pieces[0] + " " + pieces[1],
                    ExpectedLength = 0,
                    ActualLength = count
                });
            }
            return differences;
        }

        private static string MarkupClass(string key, bool lost) {
            string kind = key.StartsWith("ns ", StringComparison.Ordinal) ? "elements"
                : key.StartsWith("ext ", StringComparison.Ordinal) ? "extension"
                : key;
            return kind + (lost ? "-lost" : "-added");
        }
    }
}
