namespace OfficeIMO.Archives.Tests;

public sealed class SevenZipEnvelopeTests {
    [Fact]
    public void OpensAndExtractsTheNativeSolidArchiveAcrossTwentyFourVolumes() {
        string first = Fixture("native/lzma2-solid-encoded.7z.001");
        byte[] expected = File.ReadAllBytes(Fixture("a-data.bin"));
        using var inspection = ArchiveInspector.OpenSevenZipVolumes(first);
        ArchiveEntry member = Assert.Single(inspection.Entries, x => x.RawName == "a-data.bin");
        Assert.Equal(ArchiveFormat.SevenZip, inspection.Format);
        Assert.Equal(13, inspection.Entries.Count);
        Assert.Equal(ArchiveVerificationStatus.Verified, Assert.Single(inspection.Verify(new[] { member.Ordinal }).Members).Status);
        using var copy = new MemoryStream();
        inspection.CopyTo(member.Ordinal, copy);
        Assert.Equal(expected, copy.ToArray());

        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { IncludeFile = path => path == "a-data.bin" };
        ArchiveExtractionResult extraction = ArchiveExtractor.ExtractSevenZipVolumes(first, output.Destination, options);
        Assert.Equal("a-data.bin", Assert.Single(extraction.Files).RelativePath);
        Assert.Equal(expected, File.ReadAllBytes(Path.Combine(output.Destination, "a-data.bin")));
        Assert.Equal(inspection.InputLength, extraction.ResourceUsage.InputBytes);
    }

    [Fact]
    public void SupportsOrderedPartStreamsAtTheirCurrentPositionsAndAnEmptyPart() {
        byte[] source = File.ReadAllBytes(Fixture("lzma2-solid-encoded.7z"));
        using var beginning = new MemoryStream(new byte[] { 0xff }.Concat(source.Take(7)).ToArray()) { Position = 1 };
        using var empty = new MemoryStream();
        using var end = new MemoryStream(source.Skip(7).ToArray());
        var parts = new[] { beginning, empty, end };
        var options = new ArchiveMemberReadOptions { IncludeFile = path => path == "b-solid-neighbor.bin" };

        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadSevenZipVolumes(parts, options));

        Assert.Equal(File.ReadAllBytes(Fixture("b-solid-neighbor.bin")), member.Data);
        Assert.All(parts, part => Assert.Equal(part.Length, part.Position));
        beginning.Position = 1;
        end.Position = 0;
        Assert.Equal(13, ArchiveFormatReader.ListSevenZipVolumes(parts).Count);
        beginning.Position = 1;
        end.Position = 0;
        using ArchiveInspection inspection = ArchiveInspector.OpenSevenZipVolumes(parts);
        Assert.Equal(source.Length, inspection.InputLength);
        beginning.Position = 1;
        end.Position = 0;
        using var output = new ArchiveFixtures();
        var extractionOptions = new ArchiveExtractionOptions { IncludeFile = path => path == "b-solid-neighbor.bin" };
        ArchiveExtractor.ExtractSevenZipVolumes(parts, output.Destination, extractionOptions);
        Assert.Equal(member.Data, File.ReadAllBytes(Path.Combine(output.Destination, member.RelativePath)));
    }

    [Fact]
    public void MissingIntermediateVolumeLeavesNoPublishedDirectory() {
        using var output = new ArchiveFixtures();
        string first = Fixture("native/lzma2-solid-encoded.7z.001");
        string third = Fixture("native/lzma2-solid-encoded.7z.003");
        string supplied = Path.Combine(output.Root, Path.GetFileName(first));
        File.Copy(first, supplied);
        File.Copy(third, Path.Combine(output.Root, Path.GetFileName(third)));

        Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.ExtractSevenZipVolumes(supplied, output.Destination));
        Assert.False(Directory.Exists(output.Destination));
        Assert.Empty(Directory.GetDirectories(output.Root, ".officeimo-archive-*"));
    }

    [Fact]
    public void TotalInputLimitCoversAllVolumesBeforePublishing() {
        string first = Fixture("native/lzma2-solid-encoded.7z.001");
        long length = new FileInfo(Fixture("lzma2-solid-encoded.7z")).Length;
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { MaxInputBytes = length - 1 };

        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ArchiveExtractor.ExtractSevenZipVolumes(first, output.Destination, options));

        Assert.Equal(nameof(ArchiveExtractionOptions.MaxInputBytes), error.LimitName);
        Assert.False(Directory.Exists(output.Destination));
    }

    [Theory]
    [InlineData("inert-prepended.sfx.bin")]
    [InlineData("raw-magic-decoy.7z")]
    [InlineData("bad-start-crc-leading-decoy.7z")]
    public void FindsTheFirstValidStartAndUsesSignatureRelativeOffsets(string file) {
        string path = Fixture("prefix/" + file);
        var options = new ArchiveInspectionOptions { MaxSevenZipPrefixBytes = 4096 };
        using var inspection = ArchiveInspector.Open(path, options);
        ArchiveEntry member = Assert.Single(inspection.Entries, x => x.RawName == "a-data.bin");
        using var copy = new MemoryStream();
        inspection.CopyTo(member.Ordinal, copy);
        Assert.Equal(File.ReadAllBytes(Fixture("a-data.bin")), copy.ToArray());
    }

    [Fact]
    public void DoesNotBacktrackAfterChoosingACrcValidStart() {
        string path = Fixture("prefix/bad-next-crc-leading-decoy.7z");
        var options = new ArchiveInspectionOptions { MaxSevenZipPrefixBytes = 4096 };

        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveInspector.Open(path, options));

        Assert.Contains("next header", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData((byte)0)]
    [InlineData((byte)1)]
    public void PrefixedDiscoveryChoosesACrcValidSevenZipOverUnvalidatedRarMagic(byte rarVersion) {
        byte[] prefix = { 0x20, 0x52, 0x61, 0x72, 0x21, 0x1a, 0x07, rarVersion, 0x00 };
        byte[] archive = File.ReadAllBytes(Fixture("lzma2-solid-encoded.7z"));
        using var source = new MemoryStream(prefix.Concat(archive).ToArray());
        var options = new ArchiveInspectionOptions { MaxSevenZipPrefixBytes = prefix.Length };

        using ArchiveInspection inspection = ArchiveInspector.Open(source, options);

        Assert.Equal(ArchiveFormat.SevenZip, inspection.Format);
        ArchiveEntry member = Assert.Single(inspection.Entries, x => x.RawName == "a-data.bin");
        using var copy = new MemoryStream();
        inspection.CopyTo(member.Ordinal, copy);
        Assert.Equal(File.ReadAllBytes(Fixture("a-data.bin")), copy.ToArray());
    }

    [Fact]
    public void CanExtractAPrefixedArchiveWhoseSignatureCrossesPartBoundaries() {
        string first = Fixture("prefix/split-case.7z.001");
        using var output = new ArchiveFixtures();
        Assert.Throws<NotSupportedException>(() => ArchiveInspector.OpenSevenZipVolumes(first));
        var options = new ArchiveExtractionOptions { MaxSevenZipPrefixBytes = 70, IncludeFile = path => path == "a-data.bin" };

        ArchiveExtractor.ExtractSevenZipVolumes(first, output.Destination, options);

        Assert.Equal(File.ReadAllBytes(Fixture("a-data.bin")), File.ReadAllBytes(Path.Combine(output.Destination, "a-data.bin")));
    }

    [Fact]
    public void ScanLimitIncludesTheExactSignatureStart() {
        const int offset = 8 * 1024 * 1024;
        byte[] archive = File.ReadAllBytes(Fixture("lzma2-solid-encoded.7z"));
        var envelope = new byte[offset + archive.Length];
        Buffer.BlockCopy(archive, 0, envelope, offset, archive.Length);
        var options = new ArchiveMemberReadOptions { MaxSevenZipPrefixBytes = offset - 1, IncludeFile = path => path == "a-data.bin" };
        Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ReadSevenZip(envelope, options));

        options.MaxSevenZipPrefixBytes = offset;
        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadSevenZip(envelope, options));

        Assert.Equal(File.ReadAllBytes(Fixture("a-data.bin")), member.Data);
    }

    [Fact]
    public void VolumeInspectionConsumesOnlyTheSharedBudgetAndOneProbeByte() {
        byte[] source = File.ReadAllBytes(Fixture("lzma2-solid-encoded.7z"));
        using var part = new MemoryStream(source);
        var options = new ArchiveInspectionOptions {
            OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxInputBytes = 32 })
        };

        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ArchiveInspector.OpenSevenZipVolumes(new[] { part }, options));

        Assert.Equal("Operation.MaxInputBytes", error.LimitName);
        Assert.Equal(33, part.Position);
    }

    [Fact]
    public void GenericArchiveApisStillRecognizeZipContentWithAVolumeSuffix() {
        using var output = new ArchiveFixtures();
        string path = Path.Combine(output.Root, "mislabeled.7z.001");
        byte[] source = { 1, 2, 3 };
        ZipArchiveWriter.Create(path, new[] { ArchiveWriteEntry.File("file.bin", source) });

        using ArchiveInspection inspection = ArchiveInspector.Open(path);
        Assert.Equal(ArchiveFormat.Zip, inspection.Format);
        ArchiveExtractor.Extract(path, output.Destination);
        Assert.Equal(source, File.ReadAllBytes(Path.Combine(output.Destination, "file.bin")));
    }

    private static string Fixture(string name) =>
        Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipEnvelope", name);
}
