using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Tests;
using Xunit;

namespace OfficeIMO.Drawing.Tests;

public sealed partial class ImageMetadataEvidenceTests {
    private const string InteropText = "Zażółć gęślą jaźń 文字";

    [Theory]
    [InlineData("Png", "exiftool-metadata.png", false)]
    [InlineData("Jpeg", "exiftool-metadata.jpg", true)]
    [InlineData("Webp", "exiftool-metadata.webp", false)]
    [InlineData("Tiff", "exiftool-metadata.tif", true)]
    public void MetadataWrittenByAnIndependentProducerIsRead(string folder, string file, bool hasIptc) {
        byte[] image = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Images", folder, file));

        OfficeImageMetadataInspection inspection = OfficeImageMetadata.Inspect(image);
        OfficeImageMetadata metadata = OfficeImageMetadata.Read(image);

        // TIFF image-layout fields (width, strips, ...) are reported as not decoded; they are not metadata profiles.
        Assert.Empty(inspection.Issues);
        Assert.Contains(inspection.XmpProperties, property => property.Value == InteropText);
        Assert.Contains(inspection.XmpProperties, property => property.Value != null && property.Value.StartsWith("Independent producer Independent producer", StringComparison.Ordinal));
        Assert.True(inspection.IccProfile?.IsStructurallyValid);
        Assert.Equal(InteropIcc("icc-dci-p3-matrix.icc"), metadata.IccProfile);
        Assert.Equal("OfficeIMO interop", metadata.GetExifValue(OfficeExifTag.Artist)?.Value);
        if (hasIptc) {
            List<(int Record, int DataSet, string Value)> iptc = IptcDataSets(metadata.IptcProfile!);
            Assert.Contains((2, 5, InteropText), iptc);
            Assert.Equal(new[] { "alpha", "beta" }, iptc.Where(item => item.Record == 2 && item.DataSet == 25).Select(item => item.Value));
        } else {
            Assert.Null(metadata.IptcProfile);
        }
    }

    [ExifToolInteropTheory]
    [InlineData("Png", "exiftool-metadata.png", false)]
    [InlineData("Jpeg", "exiftool-metadata.jpg", true)]
    [InlineData("Webp", "exiftool-metadata.webp", false)]
    [InlineData("Tiff", "exiftool-metadata.tif", true)]
    public void ExifToolReadsContainerMetadataWrittenByOfficeImo(string folder, string file, bool hasIptc) {
        string extension = Path.GetExtension(file);
        // A simple (non-VP8X) WebP exercises the extended-header insertion path.
        byte[] source = folder == "Webp" ? Convert.FromBase64String("UklGRhoAAABXRUJQVlA4TA0AAAAvAAAAEAcQERGIiP4HAA==")
            : OfficeImageMetadata.Remove(File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Images", folder, file)), OfficeImageMetadataProfileKinds.All).EncodedBytes;
        // The CMYK profile is larger than one JPEG APP2 segment, so it is split across several.
        byte[] icc = InteropIcc("littlecms-cmyk-lut.icc");
        string creator = InteropText + " " + new string('x', 400);
        var metadata = OfficeImageMetadata.Read(source);
        metadata.XmpProfile = ReviewXmp(creator);
        metadata.IccProfile = icc;
        metadata.SetExifValue(OfficeExifTag.Artist, "OfficeIMO writer");
        // Exif requires YCbCrPositioning in IFD0 of a JPEG primary image; it is caller content, not container framing.
        if (folder == "Jpeg") metadata.SetExifValue(new OfficeExifTag(531, OfficeExifDataType.Short), (ushort)1);
        if (hasIptc) metadata.IptcProfile = IptcProfile(InteropText, "alpha", "beta");

        byte[] written = OfficeImageMetadata.Apply(source, metadata);

        string[] values = Encoding.UTF8.GetString(RunExifTool(written, extension, "-charset UTF8 -charset iptc=UTF8 -s3 -f -XMP-dc:Creator -EXIF:Artist -IPTC:ObjectName -IPTC:Keywords"))
            .Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(line => line.TrimEnd('\r')).ToArray();
        Assert.Equal(new[] { creator, "OfficeIMO writer", hasIptc ? InteropText : "-", hasIptc ? "alpha, beta" : "-" }, values);
        Assert.Equal(icc, RunExifTool(written, extension, "-b -ICC_Profile"));
        string[] warnings = Encoding.UTF8.GetString(RunExifTool(written, extension, "-validate -warning -a -s3"))
            .Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(line => line.Trim())
            .Where(line => line != "OK" && !line.EndsWith(" Warning", StringComparison.Ordinal) && !line.EndsWith(" Warnings", StringComparison.Ordinal)).ToArray();
        Assert.Empty(warnings);

        // The other direction for the multi-segment case: ExifTool splits the large profile and OfficeIMO joins it.
        Assert.Equal(icc, OfficeImageMetadata.Read(RunExifTool(source, extension, "-o - \"-ICC_Profile<=" + InteropIccPath("littlecms-cmyk-lut.icc") + "\"")).IccProfile);
    }

    [Fact]
    public void TiffKeepsTheLengthOfAnExtendedIptcDataSet() {
        // 32,768 bytes need the extended length form; the record is 32,775 bytes, so TIFF pads it by one.
        byte[] record = new byte[] { 0x1C, 2, 0xCA, 0x80, 2, 0x80, 0 }.Concat(Enumerable.Repeat((byte)'a', 0x8000)).ToArray();
        byte[] source = InteropTiff();
        var metadata = OfficeImageMetadata.Read(source);
        metadata.IptcProfile = record;

        Assert.Equal(record, OfficeImageMetadata.Read(OfficeImageMetadata.Apply(source, metadata)).IptcProfile);
    }

    [Fact]
    public void TiffInspectionIsIncompleteOnlyWhenATagThatIsNotLayoutWasNotDecoded() {
        byte[] source = InteropTiff();
        Assert.Empty(OfficeImageMetadata.Inspect(source).Issues);

        // Turn the last tag of the first directory into a private one, which keeps the tags sorted.
        bool little = source[0] == 'I';
        int Read16(int at) => little ? source[at] | source[at + 1] << 8 : source[at] << 8 | source[at + 1];
        int directory = little ? Read16(4) | Read16(6) << 16 : Read16(4) << 16 | Read16(6);
        int entry = directory + 2 + (Read16(directory) - 1) * 12;
        source[entry] = (byte)(little ? 65000 & 0xFF : 65000 >> 8);
        source[entry + 1] = (byte)(little ? 65000 >> 8 : 65000 & 0xFF);
        Assert.Contains("exif:tiff-value-not-decoded", OfficeImageMetadata.Inspect(source).Issues);
    }

    private static byte[] InteropTiff() => File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Images", "Tiff", "exiftool-metadata.tif"));

    private static string InteropIccPath(string name) => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Drawing.Tests", "TestAssets", "IccColorCorpus", name);
    private static byte[] InteropIcc(string name) => File.ReadAllBytes(InteropIccPath(name));

    /// <summary>Encodes IPTC IIM: UTF-8 coded character set, record version, object name and keywords.</summary>
    private static byte[] IptcProfile(string objectName, params string[] keywords) {
        using var output = new MemoryStream();
        void DataSet(byte record, byte dataSet, byte[] value) {
            output.WriteByte(0x1C); output.WriteByte(record); output.WriteByte(dataSet);
            output.WriteByte((byte)(value.Length >> 8)); output.WriteByte((byte)value.Length); output.Write(value, 0, value.Length);
        }
        DataSet(1, 90, new byte[] { 0x1B, 0x25, 0x47 });
        DataSet(2, 0, new byte[] { 0, 4 });
        DataSet(2, 5, Encoding.UTF8.GetBytes(objectName));
        foreach (string keyword in keywords) DataSet(2, 25, Encoding.UTF8.GetBytes(keyword));
        return output.ToArray();
    }

    private static List<(int Record, int DataSet, string Value)> IptcDataSets(byte[] iptc) {
        var result = new List<(int, int, string)>();
        for (int cursor = 0; cursor + 5 <= iptc.Length && iptc[cursor] == 0x1C;) {
            int length = (iptc[cursor + 3] << 8) | iptc[cursor + 4];
            Assert.True(length < 0x8000 && cursor + 5 + length <= iptc.Length, "IPTC data set is truncated or uses an extended length.");
            result.Add((iptc[cursor + 1], iptc[cursor + 2], Encoding.UTF8.GetString(iptc, cursor + 5, length)));
            cursor += 5 + length;
        }
        return result;
    }

    private sealed class ExifToolInteropTheoryAttribute : TheoryAttribute {
        public ExifToolInteropTheoryAttribute() {
            string? value = Environment.GetEnvironmentVariable("OFFICEIMO_RUN_EXIFTOOL_INTEROP");
            if (!string.Equals(value, "1", StringComparison.Ordinal) && !string.Equals(value, "true", StringComparison.OrdinalIgnoreCase)) {
                Skip = "Set OFFICEIMO_RUN_EXIFTOOL_INTEROP=1 with exiftool on PATH to check OfficeIMO output with ExifTool.";
            }
        }
    }
}
