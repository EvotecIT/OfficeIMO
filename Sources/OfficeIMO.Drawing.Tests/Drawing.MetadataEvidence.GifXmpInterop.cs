using System.Diagnostics;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Tests;
using Xunit;

namespace OfficeIMO.Drawing.Tests;

public sealed partial class ImageMetadataEvidenceTests {
    private const string GifXmpCreator = "Zażółć gęślą jaźń 文字";

    [Fact]
    public void GifXmpWrittenByAnIndependentProducerIsReadAsOneUtf8Packet() {
        byte[] gif = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Images", "Gif", "exiftool-xmp.gif"));

        OfficeImageMetadataInspection result = OfficeImageMetadata.Inspect(gif);

        Assert.True(result.IsComplete);
        Assert.Contains(result.XmpProperties, property => property.Value == GifXmpCreator);
        Assert.Contains(result.XmpProperties, property => property.Value != null && property.Value.StartsWith("Independent producer Independent producer", StringComparison.Ordinal));
    }

    [Fact]
    public void GifXmpWithANonAsciiRootElementRoundTrips() {
        byte[] xmp = Encoding.UTF8.GetBytes("<文:RDF xmlns:文='http://www.w3.org/1999/02/22-rdf-syntax-ns#' xmlns:dc='http://purl.org/dc/elements/1.1/'><文:Description dc:creator='Root'/></文:RDF>");
        var metadata = OfficeImageMetadata.Read(ReviewGif());
        metadata.XmpProfile = xmp;

        byte[] written = OfficeImageMetadata.Apply(ReviewGif(), metadata);

        Assert.Equal(xmp, OfficeImageMetadata.Read(written).XmpProfile);
    }

    [Fact]
    public void GifKeepsUnchangedLegacyEncodedXmpWhenOtherMetadataIsApplied() {
        byte[] legacy = Encoding.ASCII.GetBytes("<?xml version='1.0' encoding='ISO-8859-1'?><x:xmpmeta xmlns:x='adobe:ns:meta/' title='Caf#'/>");
        legacy[Array.IndexOf(legacy, (byte)'#')] = 0xE9;
        byte[] source = ReviewGif(ReviewGifApplication("XMP DataXMP", legacy, rawXmp: true));
        OfficeImageMetadata metadata = OfficeImageMetadata.Read(source);
        Assert.Equal(legacy, metadata.XmpProfile);

        byte[] output = OfficeImageMetadata.Apply(source, metadata);

        Assert.Equal(legacy, OfficeImageMetadata.Read(output).XmpProfile);
        Assert.Throws<FormatException>(() => OfficeImageMetadata.Apply(ReviewGif(), metadata));
    }

    [Fact]
    public void GifRejectsXmpItCouldNotReadBack() {
        var metadata = OfficeImageMetadata.Read(ReviewGif());
        metadata.XmpProfile = Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes("<x:xmpmeta xmlns:x='adobe:ns:meta/'/>")).ToArray();

        Assert.Throws<FormatException>(() => OfficeImageMetadata.Apply(ReviewGif(), metadata));
        // A packet that declares another encoding and uses its bytes is not UTF-8 either.
        metadata.XmpProfile = Encoding.ASCII.GetBytes("<?xml version='1.0' encoding='ISO-8859-1'?><x:xmpmeta xmlns:x='adobe:ns:meta/' title='Caf").Concat(new byte[] { 0xE9 }).Concat(Encoding.ASCII.GetBytes("'/>")).ToArray();
        Assert.Throws<FormatException>(() => OfficeImageMetadata.Apply(ReviewGif(), metadata));
    }

    [ExifToolInteropFact]
    public void ExifToolReadsGifXmpWrittenByOfficeImo() {
        var metadata = OfficeImageMetadata.Read(ReviewGif());
        metadata.XmpProfile = ReviewXmp(GifXmpCreator + " " + new string('x', 400));
        string path = Path.Combine(Path.GetTempPath(), "officeimo-gif-xmp-" + Guid.NewGuid().ToString("N") + ".gif");
        try {
            File.WriteAllBytes(path, OfficeImageMetadata.Apply(ReviewGif(), metadata));
            var start = new ProcessStartInfo("exiftool", "-charset UTF8 -s3 -XMP-dc:Creator \"" + path + "\"") {
                RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false,
                StandardOutputEncoding = Encoding.UTF8
            };
            using Process process = Process.Start(start)!;
            string output = process.StandardOutput.ReadToEnd();
            string error = process.StandardError.ReadToEnd();
            process.WaitForExit();
            Assert.True(process.ExitCode == 0, error);
            Assert.Equal(GifXmpCreator + " " + new string('x', 400), output.Trim());
        } finally {
            File.Delete(path);
        }
    }

    private sealed class ExifToolInteropFactAttribute : FactAttribute {
        public ExifToolInteropFactAttribute() {
            string? value = Environment.GetEnvironmentVariable("OFFICEIMO_RUN_EXIFTOOL_INTEROP");
            if (!string.Equals(value, "1", StringComparison.Ordinal) && !string.Equals(value, "true", StringComparison.OrdinalIgnoreCase)) {
                Skip = "Set OFFICEIMO_RUN_EXIFTOOL_INTEROP=1 with exiftool on PATH to check OfficeIMO output with ExifTool.";
            }
        }
    }
}
