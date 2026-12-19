using System.IO.Compression;
using System.Text;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Provenance;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed partial class ProvenanceCoreContracts {
    internal static byte[] CreateManifestStoreForLifecycleTests() => CreateManifestStore();

    [Fact]
    public void JpegRemovesExactApp11SequenceAndPreservesOtherSegments() {
        byte[] manifest = CreateManifestStore(324);
        byte[] unrelated = CreateJpegSegment(0xEB, Encoding.ASCII.GetBytes("not-c2pa"));
        byte[] first = CreateJpegApp11(manifest, 0, 40, instance: 7, sequence: 1);
        byte[] second = CreateJpegApp11(manifest, 40, manifest.Length - 40, instance: 7, sequence: 2);
        byte[] jpeg = CreateValidJpeg(unrelated, first, second);

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(jpeg, "fixture.jpg");
        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(jpeg, "fixture.jpg");

        Assert.Single(report.Evidence);
        Assert.True(report.Evidence[0].IsStructurallyValid);
        Assert.Equal(manifest.Length, report.Evidence[0].PayloadLength);
        Assert.Equal(CreateValidJpeg(unrelated), result.ToBytes());
        Assert.Empty(result.After.Evidence);
        Assert.False(result.WasReserialized);
    }

    [Fact]
    public void JpegPreservesMalformedOrNonContiguousApp11SequenceByDefault() {
        byte[] manifest = CreateManifestStore(324);
        byte[] first = CreateJpegApp11(manifest, 0, 40, instance: 7, sequence: 1);
        byte[] intervening = CreateJpegSegment(0xE1, Encoding.ASCII.GetBytes("unrelated"));
        byte[] second = CreateJpegApp11(manifest, 40, manifest.Length - 40, instance: 7, sequence: 2);
        byte[] jpeg = Join(new byte[] { 0xFF, 0xD8 }, first, intervening, second, new byte[] { 0xFF, 0xD9 });

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(jpeg, "fixture.jpg");

        Assert.False(result.WasChanged);
        Assert.Equal(jpeg, result.ToBytes());
    }

    [Fact]
    public void JpegCanRemoveRecognizableMalformedApp11SequenceWhenExplicitlyRequested() {
        byte[] malformedManifest = CreateManifestStore();
        WriteBigEndian(malformedManifest, 0, malformedManifest.Length + 10);
        byte[] app11 = CreateJpegApp11(malformedManifest, 0, malformedManifest.Length, instance: 7, sequence: 1);
        byte[] jpeg = Join(new byte[] { 0xFF, 0xD8 }, app11, new byte[] { 0xFF, 0xD9 });

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(jpeg, "fixture.jpg");
        OfficeProvenanceRemovalResult preserved = OfficeProvenanceRemover.Remove(jpeg, "fixture.jpg");
        OfficeProvenanceRemovalResult removed = OfficeProvenanceRemover.Remove(jpeg, "fixture.jpg", new OfficeProvenanceRemovalOptions {
            RequireStructurallyValidCarrier = false
        });

        Assert.Single(report.Evidence);
        Assert.False(report.Evidence[0].IsStructurallyValid);
        Assert.Equal(jpeg, preserved.ToBytes());
        Assert.Equal(new byte[] { 0xFF, 0xD8, 0xFF, 0xD9 }, removed.ToBytes());
    }

    [Fact]
    public void JpegIgnoresGenericApp11JumbfWithoutTheC2paIdentity() {
        byte[] generic = CreateManifestStore();
        generic[16] ^= 0x01;
        byte[] app11 = CreateJpegApp11(generic, 0, generic.Length, instance: 7, sequence: 1);
        byte[] jpeg = Join(new byte[] { 0xFF, 0xD8 }, app11, new byte[] { 0xFF, 0xD9 });

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(jpeg, "fixture.jpg");
        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(jpeg, "fixture.jpg", new OfficeProvenanceRemovalOptions {
            RequireStructurallyValidCarrier = false
        });

        Assert.Empty(report.Evidence);
        Assert.False(result.WasChanged);
        Assert.Equal(jpeg, result.ToBytes());
    }

    [Fact]
    public void JpegAcceptsFragmentedExtendedLengthJumbf() {
        byte[] manifest = CreateExtendedManifestStore(324);
        byte[] jpeg = CreateValidJpeg(
            CreateJpegApp11(manifest, 0, 50, instance: 9, sequence: 1),
            CreateJpegApp11(manifest, 50, manifest.Length - 50, instance: 9, sequence: 2));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(jpeg, "fixture.jpg");

        Assert.Single(result.Before.Evidence);
        Assert.True(result.Before.Evidence[0].IsStructurallyValid);
        Assert.Equal(manifest.Length, result.Before.Evidence[0].PayloadLength);
        Assert.Empty(result.After.Evidence);
    }

    [Fact]
    public void JpegRejectsFragmentedJumbfWithMalformedChildTail() {
        byte[] manifest = CreateManifestStore();
        Array.Resize(ref manifest, manifest.Length + 4);
        WriteBigEndian(manifest, 0, manifest.Length);
        byte[] jpeg = Join(
            new byte[] { 0xFF, 0xD8 },
            CreateJpegApp11(manifest, 0, 40, instance: 9, sequence: 1),
            CreateJpegApp11(manifest, 40, manifest.Length - 40, instance: 9, sequence: 2),
            new byte[] { 0xFF, 0xD9 });

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(jpeg, "fixture.jpg");
        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(jpeg, "fixture.jpg");

        Assert.False(Assert.Single(report.Evidence).IsStructurallyValid);
        Assert.False(result.WasChanged);
        Assert.Equal(jpeg, result.ToBytes());
    }

    [Fact]
    public void PngRemovesCabxAndPreservesEveryOtherChunkByteForByte() {
        byte[] manifest = CreateManifestStore();
        byte[] header = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };
        byte[] ihdr = CreatePngChunk("IHDR", CreateValidPngHeader());
        byte[] cabx = CreatePngChunk("caBX", manifest);
        byte[] text = CreatePngChunk("tEXt", Encoding.ASCII.GetBytes("keep\0this"));
        byte[] imageData = CreatePngChunk("IDAT", CreateValidPngImageData());
        byte[] iend = CreatePngChunk("IEND", Array.Empty<byte>());
        byte[] png = Join(header, ihdr, cabx, text, imageData, iend);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(png, "fixture.png");

        Assert.Equal(Join(header, ihdr, text, imageData, iend), result.ToBytes());
        Assert.Single(result.Changes);
        Assert.Empty(result.After.Evidence);
    }

    [Fact]
    public void PngPreservesCabxWithAnInvalidCrcByDefault() {
        byte[] header = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };
        byte[] cabx = CreatePngChunk("caBX", CreateManifestStore());
        cabx[cabx.Length - 1] ^= 0x01;
        byte[] png = Join(header, cabx, CreatePngChunk("IEND", Array.Empty<byte>()));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(png, "fixture.png");

        Assert.Single(result.Before.Evidence);
        Assert.False(result.Before.Evidence[0].IsStructurallyValid);
        Assert.False(result.WasChanged);
        Assert.Equal(png, result.ToBytes());
    }

    [Fact]
    public void PngPreservesManifestStoreWithTrailingCarrierBytesByDefault() {
        byte[] header = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };
        byte[] cabx = CreatePngChunk("caBX", Join(CreateManifestStore(), new byte[] { 1, 2, 3 }));
        byte[] png = Join(header, cabx, CreatePngChunk("IEND", Array.Empty<byte>()));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(png, "fixture.png");

        Assert.Single(result.Before.Evidence);
        Assert.False(result.Before.Evidence[0].IsStructurallyValid);
        Assert.Equal(png, result.ToBytes());
    }

    [Fact]
    public void PngPreservesCabxPlacedAfterImageDataByDefault() {
        byte[] header = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };
        byte[] png = Join(
            header,
            CreatePngChunk("IHDR", CreateValidPngHeader()),
            CreatePngChunk("IDAT", CreateValidPngImageData()),
            CreatePngChunk("caBX", CreateManifestStore()),
            CreatePngChunk("IEND", Array.Empty<byte>()));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(png, "fixture.png");

        Assert.False(Assert.Single(result.Before.Evidence).IsStructurallyValid);
        Assert.False(result.WasChanged);
        Assert.Equal(png, result.ToBytes());
    }

    [Fact]
    public void WebpRemovesC2paChunkAndRecomputesRiffLength() {
        byte[] extendedHeader = CreateVp8xChunk(advertiseXmp: false);
        byte[] keep = CreateValidVp8Chunk();
        byte[] c2pa = CreateRiffChunk("C2PA", CreateManifestStore());
        byte[] webp = CreateWebp(extendedHeader, keep, c2pa);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(webp, "fixture.webp");
        byte[] expected = CreateWebp(extendedHeader, keep);

        Assert.Equal(expected, result.ToBytes());
        Assert.Equal(expected.Length - 8, BitConverter.ToInt32(expected, 4));
        Assert.True(result.WasReserialized);
    }

    [Fact]
    public void WebpRejectsBytesBeyondTheDeclaredRiffBoundary() {
        byte[] keep = CreateValidVp8Chunk();
        byte[] suffix = Encoding.ASCII.GetBytes("suffix");
        byte[] webp = Join(CreateWebp(keep, CreateRiffChunk("C2PA", CreateManifestStore())), suffix);

        Assert.Throws<InvalidDataException>(() => OfficeProvenanceInspector.Inspect(webp, "fixture.webp"));
        Assert.Throws<InvalidDataException>(() => OfficeProvenanceRemover.Remove(webp, "fixture.webp"));
    }

    [Fact]
    public void WebpPreservesC2paChunkThatIsNotLastByDefault() {
        byte[] c2pa = CreateRiffChunk("C2PA", CreateManifestStore());
        byte[] keep = CreateValidVp8Chunk();
        byte[] webp = CreateWebp(c2pa, keep);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(webp, "fixture.webp");

        Assert.False(result.WasChanged);
        Assert.False(result.Before.Evidence[0].IsStructurallyValid);
        Assert.Equal(webp, result.ToBytes());
    }

    [Fact]
    public void AiMetadataRemovalDoesNotRemoveDisabledC2paCarriers() {
        var options = new OfficeProvenanceRemovalOptions {
            RemoveC2paManifests = false,
            RemoveAiSourceMetadata = true
        };
        byte[] manifest = CreateManifestStore();
        byte[] webp = CreateWebp(CreateValidVp8Chunk(), CreateRiffChunk("C2PA", manifest));
        byte[] tiff = CreateLittleEndianTiff(manifest);
        byte[] svg = Encoding.UTF8.GetBytes(
            $"<svg xmlns=\"http://www.w3.org/2000/svg\" xmlns:c2pa=\"http://c2pa.org/manifest\"><metadata><c2pa:manifest>{Convert.ToBase64String(manifest)}</c2pa:manifest></metadata></svg>");

        OfficeProvenanceRemovalResult webpResult = OfficeProvenanceRemover.Remove(webp, "fixture.webp", options);
        OfficeProvenanceRemovalResult tiffResult = OfficeProvenanceRemover.Remove(tiff, "fixture.tif", options);
        OfficeProvenanceRemovalResult svgResult = OfficeProvenanceRemover.Remove(svg, "fixture.svg", options);

        Assert.Equal(webp, webpResult.ToBytes());
        Assert.Equal(tiff, tiffResult.ToBytes());
        Assert.Equal(svg, svgResult.ToBytes());
        Assert.False(webpResult.WasChanged);
        Assert.False(tiffResult.WasChanged);
        Assert.False(svgResult.WasChanged);
    }

    [Fact]
    public void ProgressiveJpegAllowsMarkerSegmentsBetweenScans() {
        byte[] manifest = CreateManifestStore();
        byte[] progressive = Convert.FromBase64String(
            "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIsIxwcKDcpLDAxNDQ0Hyc5PTgyPC4zNDL/2wBDAQkJCQwLDBgNDRgyIRwhMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjIyMjL/wgARCAACAAIDASIAAhEBAxEB/8QAFQABAQAAAAAAAAAAAAAAAAAAAAX/xAAVAQEBAAAAAAAAAAAAAAAAAAAFBv/aAAwDAQACEAMQAAABigy4/8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQABBQJ//8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAgBAwEBPwF//8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAgBAgEBPwF//8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQAGPwJ//8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQABPyF//9oADAMBAAIAAwAAABAH/8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAgBAwEBPxB//8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAgBAgEBPxB//8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQABPxB//9k=");
        byte[] jpeg = InsertJpegSegments(
            progressive,
            CreateJpegApp11(manifest, 0, manifest.Length, instance: 1, sequence: 1));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(jpeg, "progressive.jpg");

        Assert.Single(result.Before.Evidence);
        Assert.True(result.Before.Evidence[0].IsStructurallyValid);
        Assert.Empty(result.After.Evidence);
    }

    [Fact]
    public void JpegPreservesTrailingDataWithAnIncompleteIncidentalStartMarker() {
        byte[] suffix = { 0x44, 0x55, 0xFF, 0xD8, 0x01, 0x02, 0x03 };
        byte[] jpeg = Join(new byte[] { 0xFF, 0xD8, 0xFF, 0xD9 }, suffix);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(jpeg, "fixture.jpg");

        Assert.Equal(jpeg, result.ToBytes());
        Assert.False(result.WasChanged);
    }

    [Fact]
    public void GifRemovesOnlyTheExactC2paApplicationExtension() {
        byte[] manifest = CreateManifestStore();
        byte[] exact = CreateGifApplication("C2PA_GIF", new byte[] { 1, 0, 0 }, manifest);
        byte[] other = CreateGifApplication("C2PA_GIF", new byte[] { 1, 0, 1 }, Encoding.ASCII.GetBytes("keep"));
        byte[] gif = Join(Encoding.ASCII.GetBytes("GIF89a"), new byte[] { 1, 0, 1, 0, 0, 0, 0 }, other, exact, CreateMinimalGifImage(), new byte[] { 0x3B });

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(gif, "fixture.gif");

        Assert.Equal(Join(Encoding.ASCII.GetBytes("GIF89a"), new byte[] { 1, 0, 1, 0, 0, 0, 0 }, other, CreateMinimalGifImage(), new byte[] { 0x3B }), result.ToBytes());
        Assert.Single(result.Changes);
    }

    [Fact]
    public void GifAppliesTheManifestLimitOnlyToTheC2paApplicationExtension() {
        byte[] unrelated = CreateGifApplication("OTHERAPP", new byte[] { 1, 0, 0 }, new byte[512]);
        byte[] c2pa = CreateGifApplication("C2PA_GIF", new byte[] { 1, 0, 0 }, CreateManifestStore());
        byte[] gif = Join(Encoding.ASCII.GetBytes("GIF89a"), new byte[] { 1, 0, 1, 0, 0, 0, 0 }, unrelated, c2pa, CreateMinimalGifImage(), new byte[] { 0x3B });
        var options = new OfficeProvenanceRemovalOptions();
        options.Limits.MaxAssetBytes = gif.Length + 1L;
        options.Limits.MaxManifestBytes = 512;

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(gif, "fixture.gif", options);

        Assert.Equal(Join(Encoding.ASCII.GetBytes("GIF89a"), new byte[] { 1, 0, 1, 0, 0, 0, 0 }, unrelated, CreateMinimalGifImage(), new byte[] { 0x3B }), result.ToBytes());
        Assert.Empty(result.After.Evidence);
    }

    [Fact]
    public void TiffRemovesTheC2paTagWithoutMovingUnrelatedPayload() {
        byte[] manifest = CreateManifestStore();
        byte[] tiff = CreateLittleEndianTiff(manifest);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(tiff, "fixture.tif");
        byte[] output = result.ToBytes();

        Assert.Equal((byte)4, output[8]);
        Assert.Equal((byte)0, output[9]);
        Assert.Equal(manifest, output.Skip(74).Take(manifest.Length).ToArray());
        Assert.True(result.WasReserialized);
        Assert.Empty(result.After.Evidence);
    }

    [Fact]
    public void TiffCombinedRemovalRetainsTheCleanedXmpEntryCount() {
        byte[] originalXmp = CreateXmpPacket();
        byte[] tiff = CreateLittleEndianTiffWithXmpBeforeC2pa(CreateManifestStore(), originalXmp);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(
            tiff,
            "fixture.tif",
            new OfficeProvenanceRemovalOptions { RequireStructurallyValidCarrier = false });
        byte[] output = result.ToBytes();

        Assert.True(result.WasChanged);
        Assert.Equal((ushort)1, BitConverter.ToUInt16(output, 8));
        Assert.Equal((ushort)700, BitConverter.ToUInt16(output, 10));
        uint cleanedLength = BitConverter.ToUInt32(output, 14);
        uint cleanedOffset = BitConverter.ToUInt32(output, 18);
        Assert.True(cleanedLength < originalXmp.Length);
        string cleaned = Encoding.UTF8.GetString(output, checked((int)cleanedOffset), checked((int)cleanedLength));
        Assert.DoesNotContain("trainedAlgorithmicMedia", cleaned, StringComparison.Ordinal);
        Assert.Contains("digitalCapture", cleaned, StringComparison.Ordinal);
    }

    [Fact]
    public void TiffPreservesXmpThatSharesStorageWithAnotherEntry() {
        byte[] xmp = CreateXmpPacket();
        byte[] tiff = CreateLittleEndianTiffWithSharedXmpStorage(xmp);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(tiff, "fixture.tif");

        Assert.False(result.WasChanged);
        Assert.Equal(tiff, result.ToBytes());
        Assert.True(result.After.HasGenerativeAiDeclaration);
    }

    [Theory]
    [InlineData(273, 279)]
    [InlineData(324, 325)]
    [InlineData(513, 514)]
    public void TiffPreservesXmpThatOverlapsReferencedImageData(int offsetsTag, int byteCountsTag) {
        byte[] xmp = CreateXmpPacket();
        byte[] tiff = CreateLittleEndianTiffWithReferencedXmpStorage(xmp, (ushort)offsetsTag, (ushort)byteCountsTag);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(tiff, "fixture.tif");

        Assert.False(result.WasChanged);
        Assert.Equal(tiff, result.ToBytes());
        Assert.True(result.After.HasGenerativeAiDeclaration);
    }

    [Fact]
    public void SvgRemovesOnlyNamespacedManifestElements() {
        string encoded = Convert.ToBase64String(CreateManifestStore());
        string svg = $"<svg xmlns=\"http://www.w3.org/2000/svg\" xmlns:c2pa=\"http://c2pa.org/manifest\"><metadata><keep>yes</keep><c2pa:manifest>{encoded}</c2pa:manifest></metadata></svg>";

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(Encoding.UTF8.GetBytes(svg), "fixture.svg");
        string output = Encoding.UTF8.GetString(result.ToBytes());

        Assert.True(result.WasReserialized);
        Assert.DoesNotContain("c2pa:manifest", output, StringComparison.Ordinal);
        Assert.Contains("<keep>yes</keep>", output, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgXmpUsesTheAssetLimitInsteadOfTheManifestLimit() {
        string svg = "<svg xmlns=\"http://www.w3.org/2000/svg\"><metadata>" +
            Encoding.UTF8.GetString(CreateXmpPacket()) +
            "</metadata><desc>" + new string('x', 256) + "</desc></svg>";
        byte[] data = Encoding.UTF8.GetBytes(svg);
        var options = new OfficeProvenanceRemovalOptions();
        options.Limits.MaxAssetBytes = data.Length + 1L;
        options.Limits.MaxManifestBytes = 64;

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(data, "fixture.svg", options);

        Assert.True(result.Before.HasGenerativeAiDeclaration);
        Assert.False(result.After.HasGenerativeAiDeclaration);
        Assert.Contains(result.After.Evidence, item => item.DigitalSourceKind == OfficeProvenanceDigitalSourceKind.DigitalCapture);
        Assert.Contains(new string('x', 256), Encoding.UTF8.GetString(result.ToBytes()), StringComparison.Ordinal);
    }

    [Fact]
    public void SvgDirectIptcElementRemovalKeepsItsContainingMetadataScope() {
        string svg = "<svg xmlns=\"http://www.w3.org/2000/svg\" xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\" " +
            "xmlns:iptc=\"http://iptc.org/std/Iptc4xmpExt/2008-02-29/\"><metadata><rdf:RDF><rdf:Description>" +
            "<iptc:DigitalSourceType rdf:resource=\"http://cv.iptc.org/newscodes/digitalsourcetype/trainedAlgorithmicMedia\"/>" +
            "</rdf:Description></rdf:RDF></metadata></svg>";

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(Encoding.UTF8.GetBytes(svg), "fixture.svg");
        string output = Encoding.UTF8.GetString(result.ToBytes());

        Assert.True(result.WasChanged);
        Assert.DoesNotContain("trainedAlgorithmicMedia", output, StringComparison.Ordinal);
        Assert.Contains("<metadata>", output, StringComparison.Ordinal);
        Assert.Contains("<rdf:Description", output, StringComparison.Ordinal);
    }

    [Fact]
    public void IptcVocabularyValuesAreReportedAsStructurallyValid() {
        string[] values = {
            "computationalCapture", "negativeFilm", "positiveFilm", "print", "minorHumanEdits",
            "softwareImage", "digitalArt", "composite", "compositeSynthetic"
        };
        string declarations = string.Join(string.Empty, values.Select(value =>
            $"<iptc:DigitalSourceType rdf:resource=\"http://cv.iptc.org/newscodes/digitalsourcetype/{value}\"/>"));
        string svg = "<svg xmlns=\"http://www.w3.org/2000/svg\"><metadata><x:xmpmeta xmlns:x=\"adobe:ns:meta/\">" +
            "<rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\"><rdf:Description " +
            "xmlns:iptc=\"http://iptc.org/std/Iptc4xmpExt/2008-02-29/\">" + declarations +
            "</rdf:Description></rdf:RDF></x:xmpmeta></metadata></svg>";

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(Encoding.UTF8.GetBytes(svg), "fixture.svg");

        Assert.Equal(values.Length, report.Evidence.Count);
        Assert.All(report.Evidence, item => Assert.True(item.IsStructurallyValid));
        Assert.Equal(OfficeProvenanceDigitalSourceKind.DigitalCapture, report.Evidence[0].DigitalSourceKind);
        Assert.Equal(
            OfficeProvenanceDigitalSourceKind.CompositeWithTrainedAlgorithmicMedia,
            report.Evidence[report.Evidence.Count - 1].DigitalSourceKind);
    }

    [Fact]
    public void ZipRemovesOnlyTheExactCaseSensitiveManifestEntry() {
        byte[] package = CreateZip(
            ("word/document.xml", Encoding.UTF8.GetBytes("<document/>")),
            ("META-INF/CONTENT_CREDENTIAL.C2PA", Encoding.ASCII.GetBytes("keep")),
            ("META-INF/content_credential.c2pa", CreateManifestStore()));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(package, "fixture.docx");
        using var archive = new ZipArchive(new MemoryStream(result.ToBytes()), ZipArchiveMode.Read);

        Assert.Null(archive.GetEntry("META-INF/content_credential.c2pa"));
        Assert.NotNull(archive.GetEntry("META-INF/CONTENT_CREDENTIAL.C2PA"));
        Assert.NotNull(archive.GetEntry("word/document.xml"));
        Assert.True(result.WasReserialized);
        Assert.All(result.Changes, change => Assert.Equal(0, change.RemovedBytes));
    }

    [Fact]
    public void ZipBlocksSignedPackageMutationByDefault() {
        byte[] package = CreateZip(
            ("[Content_Types].xml", Encoding.UTF8.GetBytes(
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Override PartName=\"/_xmlsignatures/sig1.xml\" ContentType=\"application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml\"/>" +
                "</Types>")),
            ("_xmlsignatures/sig1.xml", Encoding.UTF8.GetBytes("<signature/>")),
            ("META-INF/content_credential.c2pa", CreateManifestStore()));

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
            OfficeProvenanceRemover.Remove(package, "signed.docx"));

        Assert.Contains("invalidate package signatures", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ZipBlocksNativeOdfSignatureMutationByDefault() {
        byte[] package = CreateZip(
            ("META-INF/documentsignatures.xml", Encoding.UTF8.GetBytes("<signature/>")),
            ("META-INF/content_credential.c2pa", CreateManifestStore()));

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
            OfficeProvenanceRemover.Remove(package, "signed.odt"));

        Assert.Contains("invalidate package signatures", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ZipInspectsAndSanitizesSupportedEmbeddedImages() {
        byte[] header = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };
        byte[] image = Join(
            header,
            CreatePngChunk("IHDR", CreateValidPngHeader()),
            CreatePngChunk("caBX", CreateManifestStore()),
            CreatePngChunk("IDAT", CreateValidPngImageData()),
            CreatePngChunk("IEND", Array.Empty<byte>()));
        byte[] package = CreateZip(
            ("word/document.xml", Encoding.UTF8.GetBytes("<document/>")),
            ("word/media/image1.png", image));

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(package, "fixture.docx");
        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(package, "fixture.docx");
        byte[] cleanedImage = ReadZipEntry(result.ToBytes(), "word/media/image1.png");

        Assert.Single(report.Evidence);
        Assert.StartsWith("ZIP/word/media/image1.png/PNG/caBX", report.Evidence[0].Location, StringComparison.Ordinal);
        Assert.Empty(OfficeProvenanceInspector.Inspect(cleanedImage, "image1.png").Evidence);
        Assert.Contains(result.Changes, item => item.Location.StartsWith("ZIP/word/media/image1.png/", StringComparison.Ordinal));
        Assert.All(result.Changes, change => Assert.Equal(0, change.RemovedBytes));
    }

    [Fact]
    public void ZipInspectsAndSanitizesExtensionlessImagesByBoundedContentSniffing() {
        byte[] image = Join(
            new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A },
            CreatePngChunk("IHDR", CreateValidPngHeader()),
            CreatePngChunk("caBX", CreateManifestStore()),
            CreatePngChunk("IDAT", CreateValidPngImageData()),
            CreatePngChunk("IEND", Array.Empty<byte>()));
        byte[] package = CreateZip(("media/cover", image));

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(package, "publication.epub");
        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(package, "publication.epub");
        byte[] cleanedImage = ReadZipEntry(result.ToBytes(), "media/cover");

        Assert.Single(report.Evidence);
        Assert.StartsWith("ZIP/media/cover/PNG/caBX", report.Evidence[0].Location, StringComparison.Ordinal);
        Assert.Empty(OfficeProvenanceInspector.Inspect(cleanedImage, "cover.png").Evidence);
    }

    [Fact]
    public void ZipRemovalSkipsEmbeddedInspectionWhenDisabled() {
        byte[] image = Join(
            new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A },
            CreatePngChunk("IHDR", new byte[13]),
            CreatePngChunk("caBX", CreateManifestStore()),
            CreatePngChunk("IDAT", CreateValidPngImageData()),
            CreatePngChunk("IEND", Array.Empty<byte>()));
        byte[] package = CreateZip(
            ("META-INF/content_credential.c2pa", CreateManifestStore()),
            ("word/media/image1.png", image));
        var options = new OfficeProvenanceRemovalOptions { ProcessEmbeddedAssets = false };

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(package, "fixture.docx", options);

        Assert.Single(result.Before.Evidence);
        Assert.Empty(result.After.Evidence);
        Assert.Equal(image, ReadZipEntry(result.ToBytes(), "word/media/image1.png"));
    }

    [Fact]
    public void ZipPreservesMalformedEmbeddedSvgAndReportsADiagnostic() {
        byte[] malformedSvg = Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\"><broken></svg>");
        byte[] package = CreateZip(("word/media/image1.svg", malformedSvg));

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(package, "fixture.docx");
        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(package, "fixture.docx");

        Assert.Contains(report.Diagnostics, item => item.Contains("embedded asset was preserved", StringComparison.Ordinal));
        Assert.Equal(package, result.ToBytes());
    }

    [Fact]
    public void ZipSignedPackageBlocksOnlyWhenARequestedMutationExists() {
        byte[] signedClean = CreateZip(
            ("_xmlsignatures/sig1.xml", Encoding.UTF8.GetBytes("<signature/>")),
            ("word/document.xml", Encoding.UTF8.GetBytes("<document/>")));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(signedClean, "clean-signed.docx");

        Assert.False(result.WasChanged);
        Assert.Equal(signedClean, result.ToBytes());
    }

    [Fact]
    public void ZipEmbeddedAssetLimitIsEnforcedDuringInspection() {
        byte[] image = Join(
            new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A },
            CreatePngChunk("IEND", Array.Empty<byte>()));
        byte[] package = CreateZip(("media/1.png", image), ("media/2.png", image));

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OfficeProvenanceInspector.Inspect(
            package,
            "fixture.docx",
            new OfficeProvenanceOptions { MaxEmbeddedAssets = 1 }));
    }

    [Fact]
    public void ZipRewriteUsesTheExpandedContainerLimitForUnrelatedEntries() {
        byte[] unrelated = new byte[64 * 1024];
        byte[] package = CreateCompressedZip(
            ("large-unrelated.bin", unrelated),
            ("META-INF/content_credential.c2pa", CreateManifestStore()));
        var options = new OfficeProvenanceRemovalOptions();
        options.Limits.MaxAssetBytes = Math.Max(package.Length + 1L, 1024L);
        options.Limits.MaxManifestBytes = 512;
        options.Limits.MaxExpandedContainerBytes = 128 * 1024;

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(package, "fixture.docx", options);

        Assert.Empty(result.After.Evidence);
        Assert.Equal(unrelated, ReadZipEntry(result.ToBytes(), "large-unrelated.bin"));
    }

    [Fact]
    public void StructuredTextRemovesManifestBlockAndPreservesSurroundingText() {
        string block = "-----BEGIN C2PA MANIFEST-----\n" +
            "data:application/c2pa;base64," + Convert.ToBase64String(CreateManifestStore()) + "\n" +
            "-----END C2PA MANIFEST-----\n";
        byte[] text = Encoding.UTF8.GetBytes("before\n" + block + "after\n");

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(text, "fixture.md");

        Assert.Equal("before\nafter\n", Encoding.UTF8.GetString(result.ToBytes()));
        Assert.Single(result.Changes);
    }

    [Fact]
    public void GenericRemovalRecognizesPdfBeforeStructuredTextCarriers() {
        string block = "-----BEGIN C2PA MANIFEST-----\n" +
            "data:application/c2pa;base64," + Convert.ToBase64String(CreateManifestStore()) + "\n" +
            "-----END C2PA MANIFEST-----\n";
        byte[] pdf = Encoding.ASCII.GetBytes("%PDF-1.7\n" + block + "%%EOF\n");

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(pdf, "renamed.txt");
        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(pdf, "renamed.txt");

        Assert.Equal(OfficeProvenanceAssetFormat.Pdf, report.Format);
        Assert.Empty(report.Evidence);
        Assert.Equal(pdf, result.ToBytes());
        Assert.False(result.WasChanged);
    }

    [Fact]
    public void ProvenanceReportSnapshotsCallerOwnedCollections() {
        var evidence = new List<OfficeProvenanceEvidence> {
            new(OfficeProvenanceCarrierKind.C2paManifest, "test", true)
        };
        var diagnostics = new List<string> { "first" };
        var report = new OfficeProvenanceReport(OfficeProvenanceAssetFormat.Png, evidence, diagnostics);

        evidence.Clear();
        diagnostics.Add("second");

        Assert.Single(report.Evidence);
        Assert.Single(report.Diagnostics);
        Assert.True(report.HasC2paManifest);
    }

    [Fact]
    public void StructuredTextExtensionWinsOverSvgTextAndHandlesLoneCarriageReturns() {
        string block = "-----BEGIN C2PA MANIFEST-----\r" +
            "data:application/c2pa;base64," + Convert.ToBase64String(CreateManifestStore()) + "\r" +
            "-----END C2PA MANIFEST-----\r";
        byte[] text = Encoding.UTF8.GetBytes("literal <svg example\r" + block + "after\r");

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(text, "fixture.md");
        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(text, "fixture.md");

        Assert.Equal(OfficeProvenanceAssetFormat.StructuredText, report.Format);
        Assert.Equal("literal <svg example\rafter\r", Encoding.UTF8.GetString(result.ToBytes()));
    }

    [Fact]
    public void StructuredTextIgnoresDelimiterWordsEmbeddedInProse() {
        byte[] text = Encoding.UTF8.GetBytes(
            "This mentions -----BEGIN C2PA MANIFEST----- but is not a carrier.\n" +
            "data:application/c2pa;base64," + Convert.ToBase64String(CreateManifestStore()) + "\n" +
            "and -----END C2PA MANIFEST----- remains prose.\n");

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(text, "fixture.md");

        Assert.False(result.WasChanged);
        Assert.Equal(text, result.ToBytes());
    }

    [Fact]
    public void StructuredTextNestedStandaloneBeginDelimitersInvalidateAllCandidates() {
        string validBlock = "-----BEGIN C2PA MANIFEST-----\n" +
            "data:application/c2pa;base64," + Convert.ToBase64String(CreateManifestStore()) + "\n" +
            "-----END C2PA MANIFEST-----\n";
        byte[] text = Encoding.UTF8.GetBytes("-----BEGIN C2PA MANIFEST-----\nstale\n" + validBlock + "after\n");

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(text, "fixture.md");
        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(text, "fixture.md");

        Assert.Equal(2, report.Evidence.Count);
        Assert.All(report.Evidence, evidence => Assert.False(evidence.IsStructurallyValid));
        Assert.False(result.WasChanged);
        Assert.Equal(text, result.ToBytes());
    }

    [Fact]
    public void StructuredTextBoundsAndInvalidatesManyNestedBeginDelimiters() {
        string text = string.Concat(Enumerable.Repeat("-----BEGIN C2PA MANIFEST-----\n", 4096)) +
            "https://example.test/final.c2pa\n-----END C2PA MANIFEST-----\n";

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(
            Encoding.UTF8.GetBytes(text),
            "fixture.txt",
            new OfficeProvenanceOptions { MaxCarriers = 4096 });

        Assert.Equal(4096, report.Evidence.Count);
        Assert.All(report.Evidence, evidence => Assert.False(evidence.IsStructurallyValid));
        Assert.Contains(report.Evidence, evidence => evidence.Value == "https://example.test/final.c2pa");
    }

    [Fact]
    public void UnstructuredTextRemovesOnlyACompleteC2paVariationSelectorWrapper() {
        byte[] wrapper = CreateTextWrapper(CreateManifestStore());
        byte[] normalVariationSelector = Encoding.UTF8.GetBytes("text️ stays ");
        byte[] text = Join(normalVariationSelector, wrapper, Encoding.UTF8.GetBytes("tail"));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(text, "fixture.txt");

        Assert.Equal(Join(normalVariationSelector, Encoding.UTF8.GetBytes("tail")), result.ToBytes());
        Assert.Single(result.Changes);
    }

    [Fact]
    public void InspectionEnforcesAssetAndCarrierBounds() {
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OfficeProvenanceInspector.Inspect(
            new byte[9],
            "fixture.bin",
            new OfficeProvenanceOptions { MaxAssetBytes = 8, MaxManifestBytes = 8 }));

        byte[] png = Join(
            new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A },
            CreatePngChunk("caBX", CreateManifestStore()),
            CreatePngChunk("caBX", CreateManifestStore()),
            CreatePngChunk("IEND", Array.Empty<byte>()));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OfficeProvenanceInspector.Inspect(
            png,
            "fixture.png",
            new OfficeProvenanceOptions { MaxCarriers = 1 }));
    }

    [Fact]
    public void JpegXmpRemovesOnlyAiDigitalSourceTypeDeclarations() {
        byte[] xmp = CreateXmpPacket();
        byte[] xmpHeader = Encoding.ASCII.GetBytes("http://ns.adobe.com/xap/1.0/\0");
        byte[] jpeg = Join(new byte[] { 0xFF, 0xD8 }, CreateJpegSegment(0xE1, Join(xmpHeader, xmp)), new byte[] { 0xFF, 0xD9 });

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(jpeg, "fixture.jpg");

        Assert.True(result.Before.HasGenerativeAiDeclaration);
        Assert.False(result.After.HasGenerativeAiDeclaration);
        Assert.Contains(result.After.Evidence, item => item.DigitalSourceKind == OfficeProvenanceDigitalSourceKind.DigitalCapture);
        Assert.Contains(result.Changes, item => item.Carrier == OfficeProvenanceCarrierKind.IptcDigitalSourceType);
        Assert.True(result.WasReserialized);
        Assert.Single(result.After.Evidence);
    }

    [Fact]
    public void PngXmpRemovalRewritesAValidItextChunk() {
        byte[] header = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };
        byte[] prefix = Join(Encoding.ASCII.GetBytes("XML:com.adobe.xmp"), new byte[] { 0, 0, 0, 0, 0 });
        byte[] ihdr = { 0, 0, 0, 1, 0, 0, 0, 1, 8, 2, 0, 0, 0 };
        byte[] png = Join(
            header,
            CreatePngChunk("IHDR", ihdr),
            CreatePngChunk("iTXt", Join(prefix, CreateXmpPacket())),
            CreatePngChunk("IDAT", CreateValidPngImageData()),
            CreatePngChunk("IEND", Array.Empty<byte>()));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(png, "fixture.png");

        Assert.True(result.Before.HasGenerativeAiDeclaration);
        Assert.False(result.After.HasGenerativeAiDeclaration);
        Assert.True(result.WasReserialized);
        Assert.Contains(result.After.Evidence, item => item.DigitalSourceKind == OfficeProvenanceDigitalSourceKind.DigitalCapture);
    }

    [Fact]
    public void PngXmpWithInvalidCrcIsReportedAndPreservedByDefault() {
        byte[] header = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };
        byte[] prefix = Join(Encoding.ASCII.GetBytes("XML:com.adobe.xmp"), new byte[] { 0, 0, 0, 0, 0 });
        byte[] xmp = CreatePngChunk("iTXt", Join(prefix, CreateXmpPacket()));
        xmp[xmp.Length - 1] ^= 0x01;
        byte[] png = Join(header, xmp, CreatePngChunk("IEND", Array.Empty<byte>()));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(png, "fixture.png");

        Assert.Contains(result.Before.Evidence, item => !item.IsStructurallyValid);
        Assert.Equal(png, result.ToBytes());
        Assert.False(result.WasChanged);
    }

    [Fact]
    public void WebpXmpRemovalPreservesNonAiDigitalSourceType() {
        byte[] webp = CreateWebp(
            CreateVp8xChunk(advertiseXmp: true),
            CreateValidVp8Chunk(),
            CreateRiffChunk("XMP ", CreateXmpPacket()));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(webp, "fixture.webp");

        Assert.True(result.Before.HasGenerativeAiDeclaration);
        Assert.False(result.After.HasGenerativeAiDeclaration);
        Assert.True(result.WasReserialized);
        Assert.Contains(result.After.Evidence, item => item.DigitalSourceKind == OfficeProvenanceDigitalSourceKind.DigitalCapture);
    }

    private static byte[] CreateManifestStore(int length = 284, byte[]? assertionContent = null, byte[]? assertionSalt = null) {
        if (length < 284) {
            throw new ArgumentOutOfRangeException(nameof(length), "A signed minimal manifest store requires at least 284 bytes.");
        }
        int signaturePayloadLength = length - 283;
        byte[] storeDescription = CreateBox("jumd", Join(
            C2paUuid("c2pa"), new byte[] { 0x03 }, Encoding.ASCII.GetBytes("c2pa\0")));
        byte[] manifestDescription = CreateBox("jumd", Join(
            C2paUuid("c2ma"), new byte[] { 0x03 }, Encoding.ASCII.GetBytes("m\0")));
        byte[] assertionStoreDescription = CreateBox("jumd", Join(
            C2paUuid("c2as"), new byte[] { 0x03 }, Encoding.ASCII.GetBytes("c2pa.assertions\0")));
        byte[] assertionDescription = CreateBox("jumd", Join(
            C2paUuid("c2ac"), new byte[] { assertionSalt == null ? (byte)0x03 : (byte)0x13 }, Encoding.ASCII.GetBytes("c2pa.test\0"),
            assertionSalt ?? Array.Empty<byte>()));
        byte[] assertionStore = CreateBox("jumb", Join(assertionStoreDescription,
            CreateBox("jumb", Join(assertionDescription, assertionContent ?? CreateBox("cbor", new byte[] { 0xA0 })))));
        byte[] claimDescription = CreateBox("jumd", Join(
            C2paUuid("c2cl"), new byte[] { 0x03 }, Encoding.ASCII.GetBytes("c2pa.claim\0")));
        byte[] claim = CreateBox("jumb", Join(claimDescription, CreateBox("cbor", new byte[] { 0xA0 })));
        byte[] signatureDescription = CreateBox("jumd", Join(
            C2paUuid("c2cs"), new byte[] { 0x03 }, Encoding.ASCII.GetBytes("c2pa.signature\0")));
        byte[] signature = CreateBox("jumb", Join(
            signatureDescription,
            CreateBox("cbor", Enumerable.Repeat((byte)0xA0, signaturePayloadLength).ToArray())));
        return CreateBox("jumb", Join(storeDescription, CreateBox("jumb", Join(manifestDescription, assertionStore, claim, signature))));
    }

    private static byte[] CreateExtendedManifestStore(int length) {
        if (length < 292) {
            throw new ArgumentOutOfRangeException(nameof(length), "A signed extended-size manifest store requires at least 292 bytes.");
        }
        int signaturePayloadLength = length - 291;
        byte[] storeDescription = CreateBox("jumd", Join(
            C2paUuid("c2pa"), new byte[] { 0x03 }, Encoding.ASCII.GetBytes("c2pa\0")));
        byte[] manifestDescription = CreateBox("jumd", Join(
            C2paUuid("c2ma"), new byte[] { 0x03 }, Encoding.ASCII.GetBytes("m\0")));
        byte[] assertionStoreDescription = CreateBox("jumd", Join(
            C2paUuid("c2as"), new byte[] { 0x03 }, Encoding.ASCII.GetBytes("c2pa.assertions\0")));
        byte[] assertionDescription = CreateBox("jumd", Join(
            C2paUuid("c2ac"), new byte[] { 0x03 }, Encoding.ASCII.GetBytes("c2pa.test\0")));
        byte[] assertionStore = CreateBox("jumb", Join(assertionStoreDescription,
            CreateBox("jumb", Join(assertionDescription, CreateBox("cbor", new byte[] { 0xA0 })))));
        byte[] claimDescription = CreateBox("jumd", Join(
            C2paUuid("c2cl"), new byte[] { 0x03 }, Encoding.ASCII.GetBytes("c2pa.claim\0")));
        byte[] claim = CreateBox("jumb", Join(claimDescription, CreateBox("cbor", new byte[] { 0xA0 })));
        byte[] signatureDescription = CreateBox("jumd", Join(
            C2paUuid("c2cs"), new byte[] { 0x03 }, Encoding.ASCII.GetBytes("c2pa.signature\0")));
        byte[] signature = CreateBox("jumb", Join(
            signatureDescription,
            CreateBox("cbor", Enumerable.Repeat((byte)0xA0, signaturePayloadLength).ToArray())));
        return CreateExtendedBox("jumb", Join(
            storeDescription,
            CreateBox("jumb", Join(manifestDescription, assertionStore, claim, signature))));
    }

    private static byte[] C2paUuid(string code) => Join(
        Encoding.ASCII.GetBytes(code),
        new byte[] { 0x00, 0x11, 0x00, 0x10, 0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71 });

    private static byte[] CreateBox(string type, byte[] payload) {
        byte[] box = new byte[payload.Length + 8];
        WriteBigEndian(box, 0, box.Length);
        Encoding.ASCII.GetBytes(type).CopyTo(box, 4);
        Buffer.BlockCopy(payload, 0, box, 8, payload.Length);
        return box;
    }

    private static byte[] CreateExtendedBox(string type, byte[] payload) {
        byte[] box = new byte[payload.Length + 16];
        WriteBigEndian(box, 0, 1);
        Encoding.ASCII.GetBytes(type).CopyTo(box, 4);
        WriteBigEndian64(box, 8, (ulong)box.Length);
        Buffer.BlockCopy(payload, 0, box, 16, payload.Length);
        return box;
    }

    private static byte[] CreateXmpPacket() => Encoding.UTF8.GetBytes(
        "<x:xmpmeta xmlns:x=\"adobe:ns:meta/\"><rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\">" +
        "<rdf:Description xmlns:iptc=\"http://iptc.org/std/Iptc4xmpExt/2008-02-29/\">" +
        "<iptc:DigitalSourceType rdf:resource=\"http://cv.iptc.org/newscodes/digitalsourcetype/trainedAlgorithmicMedia\"/>" +
        "<iptc:DigitalSourceType rdf:resource=\"http://cv.iptc.org/newscodes/digitalsourcetype/digitalCapture\"/>" +
        "</rdf:Description></rdf:RDF></x:xmpmeta>");

    private static byte[] CreateJpegApp11(byte[] manifest, int offset, int count, ushort instance, uint sequence) {
        byte[] payload = new byte[count + 8];
        payload[0] = 0x4A;
        payload[1] = 0x50;
        payload[2] = (byte)(instance >> 8);
        payload[3] = (byte)instance;
        WriteBigEndian(payload, 4, checked((int)sequence));
        Buffer.BlockCopy(manifest, offset, payload, 8, count);
        return CreateJpegSegment(0xEB, payload);
    }

    private static byte[] CreateValidJpeg(params byte[][] segments) => InsertJpegSegments(
        OfficeJpegCodec.Encode(new OfficeRasterImage(1, 1, OfficeColor.White)),
        segments);

    private static byte[] InsertJpegSegments(byte[] jpeg, params byte[][] segments) {
        Assert.True(jpeg.Length >= 4 && jpeg[0] == 0xFF && jpeg[1] == 0xD8);
        return Join(jpeg.Take(2).ToArray(), Join(segments), jpeg.Skip(2).ToArray());
    }

    private static byte[] CreateJpegSegment(byte marker, byte[] payload) {
        byte[] segment = new byte[payload.Length + 4];
        segment[0] = 0xFF;
        segment[1] = marker;
        int length = payload.Length + 2;
        segment[2] = (byte)(length >> 8);
        segment[3] = (byte)length;
        payload.CopyTo(segment, 4);
        return segment;
    }

    private static byte[] CreatePngChunk(string type, byte[] payload) {
        byte[] chunk = new byte[payload.Length + 12];
        WriteBigEndian(chunk, 0, payload.Length);
        Encoding.ASCII.GetBytes(type).CopyTo(chunk, 4);
        payload.CopyTo(chunk, 8);
        WriteBigEndian(chunk, chunk.Length - 4, unchecked((int)ComputePngCrc(chunk, 4, payload.Length + 4)));
        return chunk;
    }

    private static uint ComputePngCrc(byte[] data, int offset, int count) {
        uint crc = 0xFFFFFFFF;
        for (int index = offset; index < offset + count; index++) {
            crc ^= data[index];
            for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? 0xEDB88320U ^ (crc >> 1) : crc >> 1;
        }
        return crc ^ 0xFFFFFFFF;
    }

    private static byte[] CreateRiffChunk(string type, byte[] payload) {
        byte[] chunk = new byte[8 + payload.Length + (payload.Length & 1)];
        Encoding.ASCII.GetBytes(type).CopyTo(chunk, 0);
        BitConverter.GetBytes(payload.Length).CopyTo(chunk, 4);
        payload.CopyTo(chunk, 8);
        return chunk;
    }

    private static byte[] CreateWebp(params byte[][] chunks) {
        byte[] body = Join(chunks);
        byte[] result = new byte[12 + body.Length];
        Encoding.ASCII.GetBytes("RIFF").CopyTo(result, 0);
        BitConverter.GetBytes(result.Length - 8).CopyTo(result, 4);
        Encoding.ASCII.GetBytes("WEBP").CopyTo(result, 8);
        body.CopyTo(result, 12);
        return result;
    }

    private static byte[] CreateGifApplication(string identifier, byte[] authenticationCode, byte[] payload) {
        byte[] header = Join(new byte[] { 0x21, 0xFF, 0x0B }, Encoding.ASCII.GetBytes(identifier), authenticationCode);
        using var output = new MemoryStream();
        output.Write(header, 0, header.Length);
        int offset = 0;
        while (offset < payload.Length) {
            int count = Math.Min(255, payload.Length - offset);
            output.WriteByte((byte)count);
            output.Write(payload, offset, count);
            offset += count;
        }
        output.WriteByte(0);
        return output.ToArray();
    }

    private static byte[] CreateLittleEndianTiff(byte[] manifest) {
        const int payloadOffset = 74;
        int pixelOffset = payloadOffset + manifest.Length;
        byte[] result = new byte[pixelOffset + 1];
        result[0] = result[1] = (byte)'I';
        result[2] = 42;
        result[4] = 8;
        result[8] = 5;
        WriteLittleEndianEntry(result, 10, 256, 4, 1, 1);
        WriteLittleEndianEntry(result, 22, 257, 4, 1, 1);
        WriteLittleEndianEntry(result, 34, 273, 4, 1, pixelOffset);
        WriteLittleEndianEntry(result, 46, 279, 4, 1, 1);
        WriteLittleEndianEntry(result, 58, 0xCD41, 7, manifest.Length, payloadOffset);
        manifest.CopyTo(result, payloadOffset);
        result[pixelOffset] = 0;
        return result;
    }

    private static byte[] CreateLittleEndianTiffWithXmpBeforeC2pa(byte[] manifest, byte[] xmp) {
        const int payloadOffset = 38;
        byte[] result = new byte[payloadOffset + manifest.Length + xmp.Length];
        result[0] = result[1] = (byte)'I';
        result[2] = 42;
        result[4] = 8;
        result[8] = 2;
        WriteLittleEndianEntry(result, 10, 700, 1, xmp.Length, payloadOffset + manifest.Length);
        WriteLittleEndianEntry(result, 22, 0xCD41, 7, manifest.Length, payloadOffset);
        Buffer.BlockCopy(manifest, 0, result, payloadOffset, manifest.Length);
        Buffer.BlockCopy(xmp, 0, result, payloadOffset + manifest.Length, xmp.Length);
        return result;
    }

    private static byte[] CreateLittleEndianTiffWithSharedXmpStorage(byte[] xmp) {
        const int payloadOffset = 38;
        byte[] result = new byte[payloadOffset + xmp.Length];
        result[0] = result[1] = (byte)'I';
        result[2] = 42;
        result[4] = 8;
        result[8] = 2;
        WriteLittleEndianEntry(result, 10, 700, 1, xmp.Length, payloadOffset);
        WriteLittleEndianEntry(result, 22, 65000, 1, xmp.Length, payloadOffset);
        Buffer.BlockCopy(xmp, 0, result, payloadOffset, xmp.Length);
        return result;
    }

    private static byte[] CreateLittleEndianTiffWithReferencedXmpStorage(byte[] xmp, ushort offsetsTag, ushort byteCountsTag) {
        const int payloadOffset = 50;
        byte[] result = new byte[payloadOffset + xmp.Length];
        result[0] = result[1] = (byte)'I';
        result[2] = 42;
        result[4] = 8;
        result[8] = 3;
        WriteLittleEndianEntry(result, 10, 700, 1, xmp.Length, payloadOffset);
        WriteLittleEndianEntry(result, 22, offsetsTag, 4, 1, payloadOffset);
        WriteLittleEndianEntry(result, 34, byteCountsTag, 4, 1, xmp.Length);
        Buffer.BlockCopy(xmp, 0, result, payloadOffset, xmp.Length);
        return result;
    }

    private static void WriteLittleEndianEntry(byte[] data, int offset, ushort tag, ushort type, int count, int valueOffset) {
        BitConverter.GetBytes(tag).CopyTo(data, offset);
        BitConverter.GetBytes(type).CopyTo(data, offset + 2);
        BitConverter.GetBytes(count).CopyTo(data, offset + 4);
        BitConverter.GetBytes(valueOffset).CopyTo(data, offset + 8);
    }

    private static byte[] CreateZip(params (string Name, byte[] Data)[] entries) {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach ((string name, byte[] data) in entries) {
                ZipArchiveEntry entry = archive.CreateEntry(name, CompressionLevel.NoCompression);
                using Stream target = entry.Open();
                target.Write(data, 0, data.Length);
            }
        }
        return stream.ToArray();
    }

    private static byte[] CreateCompressedZip(params (string Name, byte[] Data)[] entries) {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach ((string name, byte[] data) in entries) {
                ZipArchiveEntry entry = archive.CreateEntry(name, CompressionLevel.Optimal);
                using Stream target = entry.Open();
                target.Write(data, 0, data.Length);
            }
        }
        return stream.ToArray();
    }

    private static byte[] ReadZipEntry(byte[] package, string name) {
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        ZipArchiveEntry entry = archive.GetEntry(name) ?? throw new InvalidDataException("ZIP fixture entry was not found.");
        using Stream source = entry.Open();
        using var output = new MemoryStream();
        source.CopyTo(output);
        return output.ToArray();
    }

    private static byte[] CreateTextWrapper(byte[] manifest) {
        byte[] header = Join(Encoding.ASCII.GetBytes("C2PATXT\0"), new byte[] { 1 }, BigEndian(manifest.Length), manifest);
        var builder = new StringBuilder("\uFEFF");
        foreach (byte value in header) builder.Append(char.ConvertFromUtf32(value < 16 ? 0xFE00 + value : 0xE0100 + value - 16));
        return Encoding.UTF8.GetBytes(builder.ToString());
    }

    private static byte[] BigEndian(int value) {
        byte[] result = new byte[4];
        WriteBigEndian(result, 0, value);
        return result;
    }

    private static void WriteBigEndian(byte[] data, int offset, int value) {
        data[offset] = (byte)(value >> 24);
        data[offset + 1] = (byte)(value >> 16);
        data[offset + 2] = (byte)(value >> 8);
        data[offset + 3] = (byte)value;
    }

    private static void WriteBigEndian64(byte[] data, int offset, ulong value) {
        data[offset] = (byte)(value >> 56);
        data[offset + 1] = (byte)(value >> 48);
        data[offset + 2] = (byte)(value >> 40);
        data[offset + 3] = (byte)(value >> 32);
        data[offset + 4] = (byte)(value >> 24);
        data[offset + 5] = (byte)(value >> 16);
        data[offset + 6] = (byte)(value >> 8);
        data[offset + 7] = (byte)value;
    }

    private static byte[] Join(params byte[][] parts) {
        int length = parts.Sum(part => part.Length);
        byte[] result = new byte[length];
        int offset = 0;
        foreach (byte[] part in parts) {
            Buffer.BlockCopy(part, 0, result, offset, part.Length);
            offset += part.Length;
        }
        return result;
    }
}
