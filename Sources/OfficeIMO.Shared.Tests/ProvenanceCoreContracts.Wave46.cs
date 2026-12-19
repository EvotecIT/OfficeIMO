using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Provenance;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed partial class ProvenanceCoreContracts {
    [Fact]
    public void XmlDepthLimitCountsElementsRatherThanTextNodes() {
        using var source = XmlReader.Create(new StringReader("<root><item>text<!--comment--><![CDATA[data]]></item></root>"));
        using var bounded = new OfficeXmlLimitingReader(source, "test", maxDepth: 1,
            maxElements: 10, maxAttributes: 10, cancellationToken: default);

        while (bounded.Read()) { }
    }

    [Fact]
    public void ProvenanceXmlDepthAllowsTextAtTheDeepestElement() {
        string xml = string.Concat(Enumerable.Repeat("<e>", 257)) + "text" +
            string.Concat(Enumerable.Repeat("</e>", 257));
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));

        OfficeProvenanceXml.ValidateMaterializedNodeBudget(stream, new OfficeProvenanceOptions(), "XML");
    }

    [Fact]
    public void SvgProvenanceDepthAllowsTextAtTheDeepestElement() {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg'>" +
            string.Concat(Enumerable.Repeat("<g>", 256)) + "text" +
            string.Concat(Enumerable.Repeat("</g>", 256)) + "</svg>";

        OfficeProvenanceInspector.Inspect(Encoding.UTF8.GetBytes(svg), "image.svg");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ApngProvenanceBudgetUsesSecondaryFrameDimensions(bool translucent) {
        OfficeColor color = translucent ? OfficeColor.FromRgba(255, 0, 0, 128) : OfficeColor.Red;
        byte[] canvas = OfficePngWriter.Encode(new OfficeRasterImage(200, 200, color), OfficePngCompression.Fastest);
        byte[] small = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, color), OfficePngCompression.Fastest);
        byte[] firstControl = new byte[26], secondControl = new byte[26];
        firstControl[7] = firstControl[11] = 200;
        secondControl[3] = 1;
        secondControl[7] = secondControl[11] = 1;
        byte[] apng = Join(
            canvas.Take(8).ToArray(),
            CreatePngChunk("IHDR", canvas.Skip(16).Take(13).ToArray()),
            CreatePngChunk("acTL", new byte[] { 0, 0, 0, 2, 0, 0, 0, 0 }),
            CreatePngChunk("fcTL", firstControl),
            CreatePngChunk("IDAT", PngChunkData(canvas, "IDAT")),
            CreatePngChunk("fcTL", secondControl),
            CreatePngChunk("fdAT", Join(new byte[] { 0, 0, 0, 2 }, PngChunkData(small, "IDAT"))),
            CreatePngChunk("IEND", Array.Empty<byte>()));

        Assert.True(OfficePngContainerValidator.TryValidate(apng, default, int.MaxValue, out _, out string? reason), reason);
        Assert.True(OfficePngAnimationValidator.TryValidateStructure(apng));
        Assert.True(OfficePngReader.TryGetProvenanceDecodeBudget(apng, default, int.MaxValue, long.MaxValue, out long decodedBytes, out _, out _));
        Assert.True(OfficePngReader.TryGetValidationWorkingSetBytes(200, 200, canvas[24], canvas[25], 0, null, out long canvasBytes));
        Assert.True(OfficePngReader.TryGetValidationWorkingSetBytes(1, 1, canvas[24], canvas[25], 0, null, out long frameBytes));
        Assert.Equal(canvasBytes + frameBytes, decodedBytes);
    }

    private static byte[] PngChunkData(byte[] png, string type) {
        for (int offset = 8; offset + 12 <= png.Length;) {
            int length = (png[offset] << 24) | (png[offset + 1] << 16) |
                (png[offset + 2] << 8) | png[offset + 3];
            if (Encoding.ASCII.GetString(png, offset + 4, 4) == type)
                return png.Skip(offset + 8).Take(length).ToArray();
            offset += 12 + length;
        }
        throw new InvalidDataException("PNG chunk was not found.");
    }

    [Fact]
    public void EmbeddedPngDecodeWorkSharesThePackageBudget() {
        byte[] image = CreatePngWithC2paManifest(CreateManifestStore());
        Assert.True(OfficePngReader.TryGetProvenanceDecodeBudget(image, default, int.MaxValue, long.MaxValue, out long decodedBytes, out _, out _));
        byte[] package = CreateCompressedZip(("media/first.png", image), ("media/second.png", image));
        var options = new OfficeProvenanceOptions {
            MaxExpandedContainerBytes = 2L * (image.Length + decodedBytes) - 1L
        };

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
            OfficeProvenanceInspector.Inspect(package, "package.zip", options));
    }

    [Fact]
    public void ExtensionlessZipImageReusesTheBudgetedSniffPayload() {
        byte[] image = CreatePngWithC2paManifest(CreateManifestStore());
        byte[] package = CreateCompressedZip(("media/extensionless", image));
        Assert.True(OfficePngReader.TryGetProvenanceDecodeBudget(image, default, int.MaxValue, long.MaxValue, out long decodedBytes, out _, out _));
        var inspectionOptions = new OfficeProvenanceOptions { MaxExpandedContainerBytes = image.Length + decodedBytes };
        var removalOptions = new OfficeProvenanceRemovalOptions();
        removalOptions.Limits.MaxExpandedContainerBytes = 1024 * 1024;

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(package, "package.zip", inspectionOptions);
        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(package, "package.zip", removalOptions);

        Assert.True(report.HasC2paManifest);
        Assert.True(result.WasChanged);
        Assert.Empty(OfficeProvenanceInspector.Inspect(ReadZipEntry(result.ToBytes(), "media/extensionless"), "image.png").Evidence);
    }

    [Fact]
    public void PngProvenanceBudgetPrepassStopsAtTheConfiguredChunkCount() {
        byte[] textChunk = CreatePngChunk("tEXt", Encoding.ASCII.GetBytes("k\0v"));
        byte[] png = Join(
            new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A },
            CreatePngChunk("IHDR", new byte[] { 0, 0, 0, 1, 0, 0, 0, 1, 8, 2, 0, 0, 0 }),
            Join(Enumerable.Repeat(textChunk, 16).ToArray()),
            CreatePngChunk("IDAT", CreateValidPngImageData()),
            CreatePngChunk("IEND", Array.Empty<byte>()));

        Assert.False(OfficePngReader.TryGetProvenanceDecodeBudget(png, default, 4, long.MaxValue, out _, out _, out _));
        Assert.True(OfficePngReader.TryGetProvenanceDecodeBudget(png, default, 20, long.MaxValue, out _, out _, out _));
    }

    [Fact]
    public void WebpXmpBeforeTheFinalAnimationFrameIsStructurallyInvalid() {
        byte[] webp = CreateWebp(
            CreateVp8xChunk(advertiseXmp: true),
            CreateRiffChunk("ANMF", new byte[] { 1, 2 }),
            CreateRiffChunk("XMP ", CreateXmpPacket()),
            CreateRiffChunk("ANMF", new byte[] { 3, 4 }));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(webp, "fixture.webp");

        Assert.NotEmpty(result.Before.Evidence);
        Assert.All(result.Before.Evidence, item => Assert.False(item.IsStructurallyValid));
        Assert.False(result.WasChanged);
        Assert.Equal(webp, result.ToBytes());
    }

    [Fact]
    public void PngCarrierBeforeIendWithTrailingBytesIsStructurallyInvalid() {
        byte[] png = Join(CreatePngWithC2paManifest(CreateManifestStore()), Encoding.ASCII.GetBytes("trailing"));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(png, "fixture.png");

        Assert.False(Assert.Single(result.Before.Evidence).IsStructurallyValid);
        Assert.False(result.WasChanged);
        Assert.Equal(png, result.ToBytes());
    }

    [Fact]
    public void ZipEntryLookupUsesTheValidatedUnicodePath() {
        byte[] package = CreateZipWithUnicodePathEntry(
            "META-INF/harmless.xml",
            "META-INF/signatures.xml",
            Encoding.UTF8.GetBytes("<signatures/>"));

        Assert.True(OfficeProvenanceZip.HasEntry(
            package,
            path => path.Equals("META-INF/signatures.xml", StringComparison.Ordinal)));
    }

    [Fact]
    public void PackageHelperRewriteHonorsTheAggregateExpandedByteLimit() {
        byte[] package = CreateCompressedZip(
            ("remove.bin", new byte[] { 1 }),
            ("keep.bin", new byte[64]));

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OfficeProvenanceZip.RemoveEntries(
            package,
            path => path.Equals("remove.bin", StringComparison.Ordinal),
            maximumExpandedBytes: 32));
    }

    [Fact]
    public void TiffC2paRemovalRejectsIfdRewritesThatOverlapRetainedStorage() {
        byte[] manifest = CreateManifestStore();
        const int payloadOffset = 38;
        byte[] tiff = new byte[payloadOffset + manifest.Length];
        tiff[0] = tiff[1] = (byte)'I';
        tiff[2] = 42;
        tiff[4] = 8;
        tiff[8] = 2;
        WriteLittleEndianEntry(tiff, 10, 256, 1, 5, 26);
        WriteLittleEndianEntry(tiff, 22, 0xCD41, 7, manifest.Length, payloadOffset);
        Buffer.BlockCopy(manifest, 0, tiff, payloadOffset, manifest.Length);

        Assert.Throws<InvalidDataException>(() => OfficeProvenanceRemover.Remove(
            tiff,
            "fixture.tif",
            new OfficeProvenanceRemovalOptions { RequireStructurallyValidCarrier = false }));
    }

    [Fact]
    public void MimetypeValidationUsesThePhysicallyLeadingLocalEntry() {
        byte[] package = CreateStoredZipWithReorderedCentralDirectory(
            ("mimetype", Encoding.ASCII.GetBytes("application/epub+zip")),
            ("content.txt", Encoding.UTF8.GetBytes("content")));

        OfficeProvenanceZip.ValidateMimetypeEntry(package, "application/epub+zip", 10);
    }

    private static byte[] CreateStoredZipWithReorderedCentralDirectory(params (string Name, byte[] Data)[] entries) {
        using var output = new MemoryStream();
        using var writer = new BinaryWriter(output, Encoding.UTF8, leaveOpen: true);
        var records = new List<(byte[] Name, byte[] Data, uint Crc, uint Offset)>();
        foreach ((string name, byte[] data) in entries) {
            byte[] encodedName = Encoding.UTF8.GetBytes(name);
            uint crc = ComputePngCrc(data, 0, data.Length);
            uint offset = checked((uint)output.Position);
            writer.Write(0x04034B50U);
            writer.Write((ushort)20);
            writer.Write((ushort)0x0800);
            writer.Write((ushort)0);
            writer.Write((ushort)0);
            writer.Write((ushort)0);
            writer.Write(crc);
            writer.Write((uint)data.Length);
            writer.Write((uint)data.Length);
            writer.Write((ushort)encodedName.Length);
            writer.Write((ushort)0);
            writer.Write(encodedName);
            writer.Write(data);
            records.Add((encodedName, data, crc, offset));
        }

        uint centralOffset = checked((uint)output.Position);
        foreach ((byte[] name, byte[] data, uint crc, uint offset) in records.AsEnumerable().Reverse()) {
            writer.Write(0x02014B50U);
            writer.Write((ushort)20);
            writer.Write((ushort)20);
            writer.Write((ushort)0x0800);
            writer.Write((ushort)0);
            writer.Write((ushort)0);
            writer.Write((ushort)0);
            writer.Write(crc);
            writer.Write((uint)data.Length);
            writer.Write((uint)data.Length);
            writer.Write((ushort)name.Length);
            writer.Write((ushort)0);
            writer.Write((ushort)0);
            writer.Write((ushort)0);
            writer.Write((ushort)0);
            writer.Write(0U);
            writer.Write(offset);
            writer.Write(name);
        }
        uint centralSize = checked((uint)output.Position - centralOffset);
        writer.Write(0x06054B50U);
        writer.Write((ushort)0);
        writer.Write((ushort)0);
        writer.Write((ushort)records.Count);
        writer.Write((ushort)records.Count);
        writer.Write(centralSize);
        writer.Write(centralOffset);
        writer.Write((ushort)0);
        writer.Flush();
        return output.ToArray();
    }
}
