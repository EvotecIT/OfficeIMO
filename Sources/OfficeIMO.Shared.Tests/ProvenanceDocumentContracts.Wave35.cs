using System.IO.Compression;
using System.Text;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.OpenDocument;
using OfficeIMO.Provenance;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed partial class ProvenanceDocumentContracts {
    [Fact]
    public void MarkdownOwnerDoesNotYieldToHtmlContentSniffing() {
        string markdown = "<!doctype html>\n\n-----BEGIN C2PA MANIFEST-----\n" +
            "data:application/c2pa;base64," + Convert.ToBase64String(CreateManifestStore()) + "\n" +
            "-----END C2PA MANIFEST-----\n";

        OfficeProvenanceReport report = MarkdownProvenance.Inspect(markdown);
        OfficeProvenanceRemovalResult result = MarkdownProvenance.Remove(markdown);

        Assert.Equal(OfficeProvenanceAssetFormat.StructuredText, report.Format);
        Assert.Single(report.Evidence);
        Assert.True(result.WasChanged);
        Assert.Empty(result.After.Evidence);
        Assert.Contains("<!doctype html>", Encoding.UTF8.GetString(result.ToBytes()), StringComparison.Ordinal);
    }


    [Fact]
    public void OdfRemovalValidatesPackageEntryLimitsBeforeManifestLookup() {
        byte[] package;
        using (var output = new MemoryStream()) {
            using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
                WriteEntry(archive, "mimetype", "application/vnd.oasis.opendocument.text", CompressionLevel.NoCompression);
                for (int index = 0; index < 8; index++) WriteEntry(archive, $"Pictures/{index}.txt", "keep", CompressionLevel.Optimal);
            }
            package = RewriteFixtureWithStoredMimetype(output.ToArray());
        }
        var options = new OfficeProvenanceRemovalOptions();
        options.Limits.MaxContainerEntries = 4;

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OdfDocument.RemoveProvenance(package, "document.odt", options));
    }

    [Fact]
    public void VisioOwnershipValidationBoundsRootRelationshipXml() {
        byte[] package = CopyVisioPackageReplacingEntry(CreateSignedVisioProvenancePackage(0), "_rels/.rels",
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            string.Concat(Enumerable.Range(0, 24).Select(index =>
                $"<Relationship Id=\"rId{index}\" Type=\"urn:test\" Target=\"part{index}.xml\"/>")) +
            "</Relationships>");
        var options = new OfficeProvenanceRemovalOptions();
        options.Limits.MaxContainerEntries = 16;

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => VisioDocument.RemoveProvenance(package, "drawing.vsdx", options));
    }

    private static byte[] CopyVisioPackageReplacingEntry(byte[] package, string name, string content) {
        // Copies the package: updating it in place on .NET Framework damages its empty signature origin part.
        using var output = new MemoryStream();
        using (var source = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read))
        using (var copy = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            Assert.NotNull(source.GetEntry(name));
            foreach (ZipArchiveEntry entry in source.Entries) {
                if (entry.FullName == name) {
                    WriteEntry(copy, name, content, CompressionLevel.Optimal);
                    continue;
                }
                using var bytes = new MemoryStream();
                using (Stream input = entry.Open()) input.CopyTo(bytes);
                WriteEntry(copy, entry.FullName, bytes.ToArray(), CompressionLevel.Optimal);
            }
        }
        return output.ToArray();
    }
}
