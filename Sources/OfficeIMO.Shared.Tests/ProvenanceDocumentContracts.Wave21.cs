using System.IO.Compression;
using System.Text;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.OpenDocument;
using OfficeIMO.Provenance;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed partial class ProvenanceDocumentContracts {
    [Fact]
    public void HtmlProcessesEveryRepeatedBareStringImageSetSource() {
        string dataUri = "data:image/png;base64," + Convert.ToBase64String(CreatePngWithManifest(CreateManifestStore()));
        string html = $"<html><head><style>.x{{background:image-set(\"{dataUri}\" 1x, \"{dataUri}\" 2x)}}</style></head><body class=\"x\"></body></html>";

        OfficeProvenanceReport report = HtmlProvenance.Inspect(html);
        OfficeProvenanceRemovalResult result = HtmlProvenance.Remove(html);

        Assert.Equal(2, report.Evidence.Count);
        Assert.Equal(2, result.Changes.Count);
        Assert.Empty(result.After.Evidence);
    }

    [Theory]
    [MemberData(nameof(HtmlPreflightIgnoresInertAndIgnoredMarkupWithinEntryLimitCases))]
    public void HtmlPreflightIgnoresInertAndIgnoredMarkupWithinEntryLimit(string caseName, string html, int maximumEntries) {
        _ = caseName;
        OfficeProvenanceReport report = HtmlProvenance.Inspect(
            html, new OfficeProvenanceOptions { MaxContainerEntries = maximumEntries });

        Assert.Empty(report.Evidence);
    }

    public static IEnumerable<object[]> HtmlPreflightIgnoresInertAndIgnoredMarkupWithinEntryLimitCases() {
        {
            string falseClosings = string.Concat(Enumerable.Repeat("</scripture><div></div>", 16));
            string html = "<html><head><script>" + falseClosings + "</script></head><body><p>kept</p></body></html>";
            yield return new object[] { "HtmlDomPreflightRequiresRawTextClosingTagDelimiter", html, 8 };
        }
        {
            string manifest = Convert.ToBase64String(CreateManifestStore());
            string html = "<é><é><é><é><é><html><head><script type=\"application/c2pa\">" +
                manifest + "</script></head><body></body></html>";
            yield return new object[] { "HtmlPreflightCountsOnlyAsciiTagOpeners", html, 8 };
        }
        {
            const string html = "<html><body><div><select></div><img><img></select>";
            yield return new object[] { "IgnoredSelectEndTagsDoNotInflateHtmlPreflightCounts", html, 5 };
        }
        {
            const string html = "<form><form><form><form><form>";
            yield return new object[] { "HtmlPreflightDoesNotChargeIgnoredNestedForms", html, 4 };
        }
    }

    [Fact]
    public void MarkdownStringOverloadsRejectOversizedInputBeforeEncoding() {
        string markdown = new string('\u20ac', 128);
        var inspectOptions = new OfficeProvenanceOptions { MaxAssetBytes = 32, MaxManifestBytes = 16 };
        var removalOptions = new OfficeProvenanceRemovalOptions();
        removalOptions.Limits.MaxAssetBytes = 32;
        removalOptions.Limits.MaxManifestBytes = 16;

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => MarkdownProvenance.Inspect(markdown, inspectOptions));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => MarkdownProvenance.Remove(markdown, removalOptions));
    }

    [Fact]
    public void OdfSignatureDetectionDoesNotSwitchToOpcForContentTypesEntry() {
        byte[] package;
        using (var output = new MemoryStream()) {
            using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
                WriteEntry(archive, "mimetype", "application/vnd.oasis.opendocument.text", CompressionLevel.NoCompression);
                WriteEntry(archive, "META-INF/manifest.xml", ValidOdfManifestXml, CompressionLevel.Optimal);
                WriteEntry(archive, "content.xml", "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\"/>", CompressionLevel.Optimal);
                WriteEntry(archive, "[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>", CompressionLevel.Optimal);
                WriteEntry(archive, "META-INF/documentsignatures.xml", "<signatures/>", CompressionLevel.Optimal);
                WriteEntry(archive, "Pictures/provenance.png", CreatePngWithManifest(CreateManifestStore()), CompressionLevel.Optimal);
            }
            package = RewriteFixtureWithStoredMimetype(output.ToArray());
        }

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
            OdfDocument.RemoveProvenance(package, "document.odt"));

        Assert.Contains("invalidate package signatures", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void HtmlDataUriFragmentsArePreservedOutsideThePayload() {
        string dataUri = "data:image/png;base64," + Convert.ToBase64String(CreatePngWithManifest(CreateManifestStore())) + "#icon";
        string html = $"<html><head></head><body><img src=\"{dataUri}\"></body></html>";

        OfficeProvenanceRemovalResult result = HtmlProvenance.Remove(html);
        string output = Encoding.UTF8.GetString(result.ToBytes());

        Assert.Single(result.Before.Evidence);
        Assert.Empty(result.After.Evidence);
        Assert.Contains("#icon", output, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlManifestRemovalReportsPhysicalBytesAsUnknownAfterSerialization() {
        string manifest = Convert.ToBase64String(CreateManifestStore());
        string html = $"<html><head><script type=\"application/c2pa\">{manifest}</script></head><body></body></html>";

        OfficeProvenanceRemovalResult result = HtmlProvenance.Remove(html);

        Assert.Equal(0, Assert.Single(result.Changes).RemovedBytes);
        Assert.True(result.WasReserialized);
    }
}
