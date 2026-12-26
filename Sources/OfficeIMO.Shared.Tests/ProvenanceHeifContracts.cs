using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Provenance;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class ProvenanceHeifContracts {
    private static readonly byte[] C2paUserType = {
        0xD8, 0xFE, 0xC3, 0xD6, 0x1B, 0x0E, 0x48, 0x3C, 0x92, 0x97, 0x58, 0x28, 0x87, 0x7E, 0xC4, 0x81
    };

    [Fact]
    public void AvifLabelsAreReportedAndRemovedWithoutChangingPixelsOrOtherMetadata() {
        byte[] store = ProvenanceReviewRegressionContracts.CreateManifestStore();
        byte[] source = InsertAfterFileType(CreateAvif(), C2paBox("manifest", store, padding: 32));

        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(source, "picture.avif");

        Assert.Equal(OfficeProvenanceAssetFormat.Avif, report.Format);
        Assert.True(report.HasC2paManifest);
        Assert.True(report.HasGenerativeAiDeclaration);
        Assert.All(report.Evidence, item => Assert.True(item.IsStructurallyValid, item.Location));
        Assert.Equal(store.Length, report.Evidence.Single(item => item.Carrier == OfficeProvenanceCarrierKind.C2paManifest).PayloadLength);
        Assert.Equal(new[] { "Midjourney", "UserComment", "http://cv.iptc.org/newscodes/digitalsourcetype/trainedAlgorithmicMedia", "ComfyUI" },
            report.Evidence.Where(item => item.Carrier != OfficeProvenanceCarrierKind.C2paManifest).Select(item => item.Value));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(source, "picture.avif");

        byte[] output = result.ToBytes();
        Assert.Empty(result.After.Evidence);
        Assert.Equal(5, result.Changes.Count);
        Assert.Equal(Pixels(source), Pixels(output));
        string text = Encoding.UTF8.GetString(output);
        Assert.DoesNotContain("Midjourney", text);
        Assert.DoesNotContain("ComfyUI", text);
        Assert.DoesNotContain("Steps:", text);
        Assert.DoesNotContain("jumb", text);
        Assert.True(OfficeHeifMetadataReader.TryReadXmp(output, out string? xmp));
        Assert.Contains("Harbour at dusk", xmp);
        Assert.True(OfficeHeifMetadataReader.TryReadExifProfile(output, out OfficeImageMetadata? exif));
        Assert.Equal("Cam", exif!.GetExifValue(OfficeExifTag.Make)?.Value);
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void AvifRemovalFollowsTheSelectedLabelKinds(bool credentials, bool declarations) {
        byte[] source = InsertAfterFileType(CreateAvif(), C2paBox("manifest", ProvenanceReviewRegressionContracts.CreateManifestStore()));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(source, "picture.avif", new OfficeProvenanceRemovalOptions {
            RemoveC2paManifests = credentials, RemoveAiSourceMetadata = declarations
        });

        Assert.Equal(!credentials, result.After.HasC2paManifest);
        Assert.Equal(!declarations, result.After.HasGenerativeAiDeclaration);
        Assert.Equal(Pixels(source), Pixels(result.ToBytes()));
    }

    [Fact]
    public void AvifUpdateAndPieceHashesAtTheEndAreCutOff() {
        byte[] store = ProvenanceReviewRegressionContracts.CreateManifestStore();
        byte[] picture = InsertAfterFileType(CreateAvif(), C2paBox("original", store));
        byte[] source = Join(picture, C2paBox("merkle", Array.Empty<byte>()), C2paBox("update", store));

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(
            source, "picture.avif", new OfficeProvenanceRemovalOptions { RemoveAiSourceMetadata = false });

        Assert.False(result.After.HasC2paManifest);
        Assert.Equal(2, result.Changes.Count);
        Assert.Equal(picture.Length, result.ToBytes().Length);
        Assert.Equal(Pixels(source), Pixels(result.ToBytes()));
    }

    [Theory]
    [InlineData("duplicate")]
    [InlineData("damaged")]
    [InlineData("after-media")]
    [InlineData("orphan-hashes")]
    public void StrictRemovalKeepsAmbiguousCredentialsAndDestructiveRemovalDropsThem(string problem) {
        byte[] store = ProvenanceReviewRegressionContracts.CreateManifestStore();
        byte[] picture = CreateAvif();
        byte[] source = problem switch {
            "duplicate" => InsertAfterFileType(picture, Join(C2paBox("manifest", store), C2paBox("manifest", store))),
            "damaged" => InsertAfterFileType(picture, C2paBox("manifest", ProvenanceReviewRegressionContracts.CreateManifestStore(includeSignature: false))),
            "after-media" => Join(picture, C2paBox("manifest", store)),
            _ => Join(picture, C2paBox("merkle", new byte[] { 0xA0 }))
        };
        var options = new OfficeProvenanceRemovalOptions { RemoveAiSourceMetadata = false };

        Assert.All(OfficeProvenanceInspector.Inspect(source).Evidence.Where(item => item.Carrier == OfficeProvenanceCarrierKind.C2paManifest),
            item => Assert.False(item.IsStructurallyValid));
        Assert.Equal(source, OfficeProvenanceRemover.Remove(source, "picture.avif", options).ToBytes());

        options.RequireStructurallyValidCarrier = false;
        OfficeProvenanceRemovalResult destructive = OfficeProvenanceRemover.Remove(source, "picture.avif", options);
        Assert.True(destructive.Before.HasC2paManifest);
        Assert.False(destructive.After.HasC2paManifest);
        Assert.Equal(Pixels(source), Pixels(destructive.ToBytes()));
    }

    [Fact]
    public void AvifXmpThatGrowsWhenRewrittenMovesToANewPlace() {
        string extra = string.Concat(Enumerable.Range(1, 60).Select(index => $"<p:p{index}/>"));
        byte[] source = CreateAvif("<rdf:Description rdf:about=\"\" xmlns:p=\"urn:example\" xmp:CreatorTool=\"ComfyUI\">" + extra + "</rdf:Description>");

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(source, "picture.avif");

        Assert.Empty(result.After.Evidence);
        Assert.Equal(Pixels(source), Pixels(result.ToBytes()));
        Assert.True(OfficeHeifMetadataReader.TryReadXmp(result.ToBytes(), out string? xmp));
        Assert.Contains("p60", xmp);
    }

    [Theory]
    [InlineData(OfficeHiddenDataKinds.ImageMetadata, true)]
    [InlineData(OfficeHiddenDataKinds.ImageMetadata | OfficeHiddenDataKinds.Provenance, false)]
    public void HiddenDataCleanupStripsPrivateAvifMetadataAndKeepsLabelsUnlessSelected(OfficeHiddenDataKinds kinds, bool keepsLabels) {
        byte[] source = CreateAvif();
        var collector = new OfficeHiddenDataCollector("probe", new OfficeHiddenDataOptions { Kinds = kinds });

        byte[] output = OfficeHiddenDataAssets.ProcessImage(source, "picture.avif", collector)!;

        Assert.Equal(OfficeHiddenDataOutcome.Removed, Assert.Single(collector.Build().GetFindings(OfficeHiddenDataKinds.ImageMetadata)).Outcome);
        string text = Encoding.UTF8.GetString(output);
        Assert.DoesNotContain("Harbour at dusk", text);
        Assert.DoesNotContain("Cam\0", text);
        Assert.Equal(keepsLabels, OfficeProvenanceInspector.Inspect(output, "picture.avif").HasGenerativeAiDeclaration);
        Assert.Equal(Pixels(source), Pixels(output));
        var again = new OfficeHiddenDataCollector("probe", new OfficeHiddenDataOptions { Kinds = kinds });
        OfficeHiddenDataAssets.ProcessImage(output, "picture.avif", again);
        Assert.Empty(again.Build().GetFindings(OfficeHiddenDataKinds.ImageMetadata));
    }

    [Fact]
    public void HeicExifInsideTheItemDataBoxIsCleanedInPlace() {
        byte[] exif = Join(new byte[] { 0, 0, 0, 6 }, Encoding.ASCII.GetBytes("Exif\0\0"),
            ProvenanceAiGeneratorMetadataContracts.CreateExif("Midjourney v6", "ASCII\0\0\0holiday"));
        byte[] picture = { 1, 2, 3, 4, 5 };
        byte[] source = CreateHeic(picture, exif, exifOffset: picture.Length);

        OfficeProvenanceEvidence evidence = Assert.Single(OfficeProvenanceInspector.Inspect(source, "photo.heic").Evidence);
        Assert.Equal("Midjourney", evidence.Value);
        Assert.Equal("HEIF/item[2]-Exif/IFD0/Software", evidence.Location);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(source, "photo.heic");
        Assert.Equal(OfficeProvenanceAssetFormat.Heic, result.After.Format);
        Assert.Empty(result.After.Evidence);
        Assert.Equal(source.Length, result.ToBytes().Length);
        Assert.Contains(Encoding.ASCII.GetString(picture), Encoding.ASCII.GetString(result.ToBytes()));
    }

    private const string EmptyRdf = "<rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\">";
    private const string PrivateXmp = EmptyRdf + "<rdf:Description xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>Alice's private garden in spring</dc:title></rdf:Description></rdf:RDF>";
    private const string GainMapXmp = EmptyRdf + "<rdf:Description xmlns:HDRGainMap=\"http://ns.apple.com/HDRGainMap/1.0/\"><HDRGainMap:HDRGainMapVersion>65536</HDRGainMap:HDRGainMapVersion></rdf:Description></rdf:RDF>";

    [Fact]
    public void CleanupCoversTheMetadataOfEveryPictureAndKeepsOrientationAndDensity() {
        var main = new OfficeImageMetadata();
        main.SetExifValue(OfficeExifTag.Orientation, (ushort)6);
        main.SetExifValue(OfficeExifTag.ResolutionUnit, (ushort)3);
        main.SetExifValue(OfficeExifTag.XResolution, new OfficeRational(118, 1));
        main.SetExifValue(OfficeExifTag.YResolution, new OfficeRational(236, 1));
        main.SetExifValue(OfficeExifTag.Make, "Camera maker");
        var second = new OfficeImageMetadata();
        second.SetExifValue(OfficeExifTag.Artist, "Alice Example");
        byte[] source = CreateHeic(new[] {
            ("hvc1", "", new byte[] { 1, 2, 3 }), ("Exif", "", ExifItem(main)), ("hvc1", "", new byte[] { 4, 5 }), ("Exif", "", ExifItem(second)),
            ("mime", "", Encoding.UTF8.GetBytes(PrivateXmp)), ("mime", "", Encoding.UTF8.GetBytes(GainMapXmp))
        });

        byte[] output = Clean(source, out OfficeHiddenDataOutcome? outcome)!;

        Assert.Equal(OfficeHiddenDataOutcome.Removed, outcome);
        string text = Encoding.UTF8.GetString(output);
        Assert.DoesNotContain("Camera maker", text);
        Assert.DoesNotContain("Alice", text);
        Assert.Contains("HDRGainMapVersion>65536", text);
        Assert.True(OfficeHeifMetadataReader.TryReadExifProfile(output, out OfficeImageMetadata? exif));
        Assert.Equal((ushort)6, exif!.GetExifValue(OfficeExifTag.Orientation)?.Value);
        Assert.Equal((118D, 236D, OfficeImageResolutionUnit.PixelsPerCentimeter), (exif.HorizontalResolution, exif.VerticalResolution, exif.ResolutionUnits));
        Assert.Null(Clean(output, out outcome));
        Assert.Null(outcome);
    }

    [Theory]
    [InlineData("encoded")]
    [InlineData("damaged-exif")]
    [InlineData("truncated-file")]
    public void MetadataThatCannotBeCleanedIsReportedAsKept(string problem) {
        var readable = new OfficeImageMetadata();
        readable.SetExifValue(OfficeExifTag.Make, "Camera maker");
        byte[] source = CreateHeic(new[] {
            ("hvc1", "", new byte[] { 1, 2, 3 }), ("Exif", "", ExifItem(readable)),
            problem == "encoded" ? ("mime", "deflate", new byte[] { 9, 9, 9 }) : ("Exif", "", new byte[40])
        });
        if (problem == "truncated-file") source = Join(source, UInt32(100), Encoding.ASCII.GetBytes("free"));

        Assert.Null(Clean(source, out OfficeHiddenDataOutcome? outcome));
        Assert.NotNull(outcome);
        Assert.NotEqual(OfficeHiddenDataOutcome.Removed, outcome);
    }

    [Theory]
    [InlineData(OfficeHiddenDataKinds.ImageMetadata)]
    [InlineData(OfficeHiddenDataKinds.ImageMetadata | OfficeHiddenDataKinds.Provenance)]
    public void GainMapValuesSurviveWhenPrivateDataInTheSamePacketIsRemoved(OfficeHiddenDataKinds kinds) {
        string mixed = EmptyRdf + "<rdf:Description xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:xmp=\"http://ns.adobe.com/xap/1.0/\" " +
            "xmlns:h=\"http://ns.adobe.com/hdr-gain-map/1.0/\" xmlns:p=\"urn:alice\" h:Version=\"1.0\" xmp:CreatorTool=\"ComfyUI\"><dc:title>Alice's private garden</dc:title>" +
            "<h:GainMapMax><rdf:Seq><rdf:li>2.5</rdf:li><rdf:li>2.6</rdf:li><rdf:li>2.7</rdf:li></rdf:Seq></h:GainMapMax></rdf:Description></rdf:RDF>";
        byte[] source = CreateHeic(new[] { ("hvc1", "", new byte[] { 1, 2, 3 }), ("free", "", new byte[1]), ("mime", "", Encoding.UTF8.GetBytes(mixed + new string(' ', 600))) });
        var collector = new OfficeHiddenDataCollector("probe", new OfficeHiddenDataOptions { Kinds = kinds });

        byte[] output = OfficeHiddenDataAssets.ProcessImage(source, "photo.heic", collector)!;

        Assert.Equal(OfficeHiddenDataOutcome.Removed, Assert.Single(collector.Build().GetFindings(OfficeHiddenDataKinds.ImageMetadata)).Outcome);
        string text = Encoding.UTF8.GetString(output);
        Assert.DoesNotContain("alice", text, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("hdrgm:Version=\"1.0\"", text);
        Assert.Contains("<hdrgm:GainMapMax><rdf:Seq><rdf:li>2.5</rdf:li><rdf:li>2.6</rdf:li><rdf:li>2.7</rdf:li></rdf:Seq></hdrgm:GainMapMax>", text);
        Assert.Equal((kinds & OfficeHiddenDataKinds.Provenance) == 0, text.Contains("ComfyUI"));
    }

    [Theory]
    [InlineData("next")]
    [InlineData("330")]
    [InlineData("34665")]
    [InlineData("34853")]
    [InlineData("34665,40965")]
    public void ExifInALinkedDirectoryIsRemoved(string link) {
        byte[] tiff = CreateLinkedExif(link);
        byte[] source = CreateHeic(new[] { ("hvc1", "", new byte[] { 1, 2, 3 }), ("Exif", "", Join(new byte[4], tiff)) });

        byte[] output = Clean(source, out OfficeHiddenDataOutcome? outcome)!;

        Assert.Equal(OfficeHiddenDataOutcome.Removed, outcome);
        Assert.DoesNotContain("Alice", Encoding.ASCII.GetString(output));
        Assert.True(OfficeHeifMetadataReader.TryReadExifProfile(output, out OfficeImageMetadata? exif));
        Assert.Equal((ushort)6, exif!.GetExifValue(OfficeExifTag.Orientation)?.Value);
    }

    [Fact]
    public void AnEmptyExifItemDoesNotHideOtherMetadata() {
        byte[] source = CreateHeic(new[] { ("hvc1", "", new byte[] { 1, 2, 3 }), ("Exif", "", Array.Empty<byte>()), ("mime", "", Encoding.UTF8.GetBytes(PrivateXmp)) });

        Assert.DoesNotContain("Alice", Encoding.UTF8.GetString(Clean(source, out _)!));
    }

    [Fact]
    public void ItemSizeAndExpandedByteLimitsAreEnforced() {
        byte[] source = CreateHeic(new[] { ("hvc1", "", new byte[] { 1, 2, 3 }), ("mime", "", Encoding.UTF8.GetBytes(PrivateXmp)) });

        Assert.Throws<OfficeLimitExceededException>(() => OfficeProvenanceInspector.Inspect(source, "photo.heic", new OfficeProvenanceOptions { MaxManifestBytes = 64 }));
        Assert.Throws<OfficeLimitExceededException>(() => OfficeProvenanceInspector.Inspect(source, "photo.heic", new OfficeProvenanceOptions { MaxExpandedContainerBytes = 64 }));
        var removal = new OfficeProvenanceRemovalOptions();
        removal.Limits.MaxManifestBytes = 64;
        Assert.Throws<OfficeLimitExceededException>(() => OfficeProvenanceRemover.Remove(source, "photo.heic", removal));
    }

    [Fact]
    public void AnItemThatRunsPastItsDataBoxIsNotEdited() {
        byte[] exif = Join(new byte[4], ProvenanceAiGeneratorMetadataContracts.CreateExif("Midjourney v6", "ASCII\0\0\0holiday"));
        byte[] source = CreateHeic(new byte[] { 1, 2, 3 }, exif, exifOffset: 3, exifLength: exif.Length + 8, afterItemData: Box("free", new byte[16]));

        Assert.False(Assert.Single(OfficeProvenanceInspector.Inspect(source, "photo.heic").Evidence).IsStructurallyValid);
        Assert.Equal(source, OfficeProvenanceRemover.Remove(source, "photo.heic").ToBytes());
    }

    [Fact]
    public void AnExtendedSizeFileTypeBoxIsRecognised() {
        byte[] picture = CreateHeic(new byte[] { 1, 2, 3 }, new byte[4], exifOffset: 3);
        int length = ReadUInt32(picture, 0);
        byte[] source = Join(UInt32(1), Encoding.ASCII.GetBytes("ftyp"), new byte[4], UInt32(length + 8), picture.Skip(8).ToArray());

        Assert.Equal(OfficeProvenanceAssetFormat.Heic, OfficeProvenanceInspector.Inspect(source, "photo.heic").Format);
    }

    /// <summary>EXIF with only an orientation, and an artist in a directory reached through "next" or the given pointer tags.</summary>
    internal static byte[] CreateLinkedExif(string link) {
        // Orientation in the first directory, then one directory for each pointer, and an artist in the directory that follows the last.
        var tiff = new List<byte> { 0x49, 0x49, 42, 0, 8, 0, 0, 0 };
        byte[] orientation = { 0x12, 1, 3, 0, 1, 0, 0, 0, 6, 0, 0, 0 };
        int[] pointers = link == "next" ? Array.Empty<int>() : link.Split(',').Select(int.Parse).ToArray();
        for (int index = 0; index <= pointers.Length; index++) {
            byte[] first = index == 0 ? orientation : Array.Empty<byte>();
            bool last = index == pointers.Length;
            int end = tiff.Count + 2 + first.Length + (last ? 0 : 12) + 4;
            byte[] pointer = last ? Array.Empty<byte>() : Join(LittleEndian(pointers[index], 2), new byte[] { 4, 0, 1, 0, 0, 0 }, LittleEndian(end, 4));
            tiff.AddRange(Join(LittleEndian((first.Length + pointer.Length) / 12, 2), first, pointer, LittleEndian(last ? end : 0, 4)));
        }
        tiff.AddRange(Join(new byte[] { 1, 0, 0x3B, 1, 2, 0, 6, 0, 0, 0 }, LittleEndian(tiff.Count + 18, 4), new byte[4], Encoding.ASCII.GetBytes("Alice\0")));
        return tiff.ToArray();
    }

    private static byte[]? Clean(byte[] source, out OfficeHiddenDataOutcome? outcome) {
        var collector = new OfficeHiddenDataCollector("probe", new OfficeHiddenDataOptions { Kinds = OfficeHiddenDataKinds.ImageMetadata });
        byte[]? output = OfficeHiddenDataAssets.ProcessImage(source, "photo.heic", collector);
        outcome = collector.Build().GetFindings(OfficeHiddenDataKinds.ImageMetadata).SingleOrDefault()?.Outcome;
        return output;
    }

    private static byte[] ExifItem(OfficeImageMetadata metadata) => Join(new byte[4], metadata.EncodeExifProfile()!);

    /// <summary>A picture file with the given items stored one after another; the first is the main picture and the second describes it.</summary>
    private static byte[] CreateHeic((string Type, string ContentEncoding, byte[] Data)[] items) {
        int offset = 0;
        var entries = new List<byte[]>();
        var places = new List<byte[]>();
        for (int index = 0; index < items.Length; index++) {
            (string type, string contentEncoding, byte[] data) = items[index];
            byte[] mime = type == "mime" ? Encoding.ASCII.GetBytes("application/rdf+xml\0" + contentEncoding + "\0") : Array.Empty<byte>();
            entries.Add(Box("infe", Join(new byte[] { 2, 0, 0, 0, 0, (byte)(index + 1), 0, 0 }, Encoding.ASCII.GetBytes(type), new byte[1], mime)));
            places.Add(Join(new byte[] { 0, (byte)(index + 1), 0, 1, 0, 0, 0, 1 }, UInt32(offset), UInt32(data.Length)));
            offset += data.Length;
        }
        byte[] meta = Box("meta", Join(new byte[4],
            Box("pitm", new byte[] { 0, 0, 0, 0, 0, 1 }),
            Box("iinf", Join(new byte[] { 0, 0, 0, 0, 0, (byte)items.Length }, Join(entries.ToArray()))),
            Box("iloc", Join(new byte[] { 1, 0, 0, 0, 0x44, 0, 0, (byte)items.Length }, Join(places.ToArray()))),
            Box("iref", Join(new byte[4], Box("cdsc", new byte[] { 0, 2, 0, 1, 0, 1 }))),
            Box("idat", Join(items.Select(static item => item.Data).ToArray()))));
        return Join(Box("ftyp", Encoding.ASCII.GetBytes("heic\0\0\0\0mif1heic")), meta);
    }

    [Fact]
    public void MetadataThatSharesBytesWithThePictureIsReportedButNotEdited() {
        byte[] exif = Join(new byte[4], ProvenanceAiGeneratorMetadataContracts.CreateExif("Midjourney v6", "ASCII\0\0\0holiday"));
        byte[] source = CreateHeic(exif, Array.Empty<byte>(), exifOffset: 0, exifLength: exif.Length);

        Assert.False(Assert.Single(OfficeProvenanceInspector.Inspect(source, "photo.heic").Evidence).IsStructurallyValid);
        Assert.Equal(source, OfficeProvenanceRemover.Remove(source, "photo.heic").ToBytes());
        Assert.Equal(source, OfficeProvenanceRemover.Remove(source, "photo.heic", new OfficeProvenanceRemovalOptions { RequireStructurallyValidCarrier = false }).ToBytes());
    }

    [Theory]
    [InlineData("before-media")]
    [InlineData("at-end")]
    [InlineData("unreadable-items")]
    public void CredentialsThatCanSharePictureBytesAreNeverRemoved(string arrangement) {
        byte[] credentials = C2paBox("manifest", ProvenanceReviewRegressionContracts.CreateManifestStore(), padding: 4096);
        byte[] picture = CreateAvif();
        byte[] source = arrangement == "at-end" ? Join(picture, credentials) : InsertAfterFileType(picture, credentials);
        int locations = Encoding.GetEncoding(28591).GetString(source).IndexOf("iloc", StringComparison.Ordinal) + 4;
        if (arrangement == "unreadable-items") source[locations] = 9;
        else UInt32((arrangement == "at-end" ? picture.Length : ReadUInt32(source, 0)) + 40).CopyTo(source, locations + 8 + 6);

        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(source, "picture.avif",
            new OfficeProvenanceRemovalOptions { RequireStructurallyValidCarrier = false, RemoveAiSourceMetadata = false });

        Assert.True(result.After.HasC2paManifest);
        Assert.Empty(result.Changes);
        Assert.Equal(source, result.ToBytes());
    }

    [Fact]
    public void EveryTruncationIsRejectedOrInspectedWithoutAnUnexpectedFailure() {
        byte[] source = InsertAfterFileType(CreateAvif(), C2paBox("manifest", ProvenanceReviewRegressionContracts.CreateManifestStore()));
        for (int length = 0; length < source.Length; length++) {
            byte[] cut = source.Take(length).ToArray();
            try {
                OfficeProvenanceRemover.Remove(cut, "picture.avif", new OfficeProvenanceRemovalOptions { RequireStructurallyValidCarrier = false });
            } catch (InvalidDataException) {
            }
        }
    }

    [Fact]
    public void OtherMediaInTheSameContainerIsNotTreatedAsAPicture() {
        byte[] video = Join(Box("ftyp", Encoding.ASCII.GetBytes("isom\0\0\0\0isommp42")), Box("moov", new byte[8]));

        Assert.Equal(OfficeProvenanceAssetFormat.Unknown, OfficeProvenanceInspector.Inspect(video, "clip.mp4").Format);
    }

    private static byte[] CreateAvif(string? description = null) {
        var image = new OfficeRasterImage(24, 16, OfficeColor.CornflowerBlue);
        for (int index = 0; index < 16; index++) image.SetPixel(index, index, OfficeColor.OrangeRed);
        description ??= "<rdf:Description rdf:about=\"\" xmlns:Iptc4xmpExt=\"http://iptc.org/std/Iptc4xmpExt/2008-02-29/\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" " +
            "xmp:CreatorTool=\"ComfyUI\" Iptc4xmpExt:DigitalSourceType=\"http://cv.iptc.org/newscodes/digitalsourcetype/trainedAlgorithmicMedia\">" +
            "<dc:title><rdf:Alt><rdf:li xml:lang=\"x-default\">Harbour at dusk</rdf:li></rdf:Alt></dc:title></rdf:Description>";
        var metadata = new OfficeImageMetadata {
            XmpProfile = Encoding.UTF8.GetBytes(
                "<rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\" xmlns:xmp=\"http://ns.adobe.com/xap/1.0/\">" + description + "</rdf:RDF>")
        };
        metadata.SetExifValue(OfficeExifTag.Make, "Cam");
        if (description.Contains("Harbour")) {
            metadata.SetExifValue(OfficeExifTag.Software, "Midjourney v6");
            metadata.SetExifValue(OfficeExifTag.UserComment, Encoding.ASCII.GetBytes("ASCII\0\0\0Steps: 20, Sampler: Euler a, Seed: 1"));
        }
        return OfficeRasterImageEncoder.Encode(image, OfficeImageExportFormat.Avif, new OfficeRasterEncodingOptions { Metadata = metadata });
    }

    private static byte[] Pixels(byte[] avif) {
        Assert.True(OfficeRasterImageDecoder.TryDecode(avif, out OfficeRasterImage? image));
        return image!.GetPixels();
    }

    /// <summary>Inserts boxes and moves every item offset by their length, as a signing tool does. The writer uses 32-bit offsets.</summary>
    private static byte[] InsertAfterFileType(byte[] avif, byte[] inserted) {
        int position = ReadUInt32(avif, 0);
        byte[] output = Join(avif.Take(position).ToArray(), inserted, avif.Skip(position).ToArray());
        int table = Encoding.GetEncoding(28591).GetString(output).IndexOf("iloc", StringComparison.Ordinal) + 4 + 4 + 2;
        int count = output[table] << 8 | output[table + 1];
        for (int item = 0; item < count; item++) {
            int offset = table + 2 + item * 14 + 6;
            UInt32(ReadUInt32(output, offset) + inserted.Length).CopyTo(output, offset);
        }
        return output;
    }

    private static byte[] CreateHeic(byte[] picture, byte[] exif, int exifOffset, int? exifLength = null, byte[]? afterItemData = null) {
        static byte[] Entry(int id, string type) => Box("infe", Join(new byte[] { 2, 0, 0, 0, 0, (byte)id, 0, 0 }, Encoding.ASCII.GetBytes(type), new byte[1]));
        static byte[] Place(int id, int offset, int length) => Join(new byte[] { 0, (byte)id, 0, 1, 0, 0, 0, 1 }, UInt32(offset), UInt32(length));
        byte[] meta = Box("meta", Join(new byte[4],
            Box("pitm", new byte[] { 0, 0, 0, 0, 0, 1 }),
            Box("iinf", Join(new byte[] { 0, 0, 0, 0, 0, 2 }, Entry(1, "hvc1"), Entry(2, "Exif"))),
            Box("iloc", Join(new byte[] { 1, 0, 0, 0, 0x44, 0, 0, 2 }, Place(1, 0, picture.Length), Place(2, exifOffset, exifLength ?? exif.Length))),
            Box("iref", Join(new byte[4], Box("cdsc", new byte[] { 0, 2, 0, 1, 0, 1 }))),
            Box("idat", Join(picture, exif)), afterItemData ?? Array.Empty<byte>()));
        return Join(Box("ftyp", Encoding.ASCII.GetBytes("heic\0\0\0\0mif1heic")), meta);
    }

    private static byte[] C2paBox(string purpose, byte[] store, int padding = 0) => Box("uuid", Join(
        C2paUserType, new byte[4], Encoding.ASCII.GetBytes(purpose + "\0"), purpose == "merkle" ? Array.Empty<byte>() : new byte[8], store, new byte[padding]));

    private static byte[] Box(string type, byte[] payload) => Join(UInt32(payload.Length + 8), Encoding.ASCII.GetBytes(type), payload);
    private static byte[] UInt32(int value) => new[] { (byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value };
    private static byte[] LittleEndian(int value, int length) => Enumerable.Reverse(UInt32(value)).Take(length).ToArray();
    private static int ReadUInt32(byte[] data, int offset) => data[offset] << 24 | data[offset + 1] << 16 | data[offset + 2] << 8 | data[offset + 3];
    private static byte[] Join(params byte[][] parts) => parts.SelectMany(static part => part).ToArray();
}
