namespace OfficeIMO.Archives.Tests;

public sealed class SevenZipBranchFilterTests {
    [Theory]
    [InlineData("x86-copy.7z", "x86.bin", ArchiveCompression.Stored)]
    [InlineData("x86-lzma.7z", "x86.bin", ArchiveCompression.Lzma)]
    [InlineData("x86-lzma2.7z", "x86.bin", ArchiveCompression.Lzma2)]
    [InlineData("x86-bcj2-lzma2.7z", "x86.bin", ArchiveCompression.Bcj2)]
    [InlineData("x86-overlap-copy.7z", "x86-overlap.bin", ArchiveCompression.Stored)]
    [InlineData("x86-property-explicit-empty.7z", "x86.bin", ArchiveCompression.Stored)]
    [InlineData("x86-state-machine-chunk-3.7z", "x86-state-machine.bin", ArchiveCompression.Lzma2)]
    [InlineData("x86-state-machine-lzma2.7z", "x86-state-machine.bin", ArchiveCompression.Lzma2)]
    [InlineData("arm-copy.7z", "arm.bin", ArchiveCompression.Stored)]
    [InlineData("arm-lzma2.7z", "arm.bin", ArchiveCompression.Lzma2)]
    [InlineData("arm64-lzma2.7z", "arm64.bin", ArchiveCompression.Lzma2)]
    [InlineData("arm64-native-start-fffffffc.7z", "arm64.bin", ArchiveCompression.Stored)]
    [InlineData("arm64-native-start-00001020.7z", "arm64.bin", ArchiveCompression.Stored)]
    public void ReadsAndVerifiesNativeFilteredFolders(string archive, string source, ArchiveCompression compression) {
        byte[] expected = Fixture(source);
        byte[] wire = Fixture(archive);
        Assert.Equal(expected, Assert.Single(ArchiveFormatReader.ReadSevenZip(wire)).Data);

        using var stream = new MemoryStream(wire, writable: false);
        using var inspection = ArchiveInspector.Open(stream);
        ArchiveEntry member = Assert.Single(inspection.Entries);
        Assert.Equal(source, member.RawName);
        Assert.Equal(compression, member.Compression);
        ArchiveMemberVerification outcome = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, outcome.Status);
        using var copy = new MemoryStream();
        inspection.CopyTo(member.Ordinal, copy);
        Assert.Equal(expected, copy.ToArray());
    }

    [Theory]
    [InlineData(1)]
    [InlineData(4)]
    public void ContinuesAnInstructionAcrossUnselectedSolidMemberBytes(int operandPrefix) {
        byte[] wire = Fixture($"x86-solid-boundary-{operandPrefix}.7z");
        byte[] expected = Fixture("x86.bin").Skip(1 + operandPrefix).ToArray();
        var options = new ArchiveExtractionOptions { IncludeFile = path => path == "b-end.bin" };
        using var output = new ArchiveFixtures();

        ArchiveExtractionResult extraction = ArchiveExtractor.Extract(output.Package(wire), output.Destination, options);

        Assert.Equal("b-end.bin", Assert.Single(extraction.Files).RelativePath);
        Assert.Equal(expected, File.ReadAllBytes(Path.Combine(output.Destination, "b-end.bin")));
        Assert.Equal(expected.Length, extraction.ResourceUsage.SelectedBytes);
        Assert.Equal(Fixture("x86.bin").Length, extraction.ResourceUsage.ExpandedBytes);
    }

    [Fact]
    public void LateFilteredChecksumFailureLeavesNoPublishedDirectory() {
        byte[] wire = Fixture("x86-solid-boundary-1.7z");
        wire[32 + checked((int)BitConverter.ToUInt64(wire, 12)) - 1] ^= 0x20;
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { IncludeFile = path => path == "a-start.bin" };

        var error = Assert.Throws<ArchiveCorruptionException>(() =>
            ArchiveExtractor.Extract(output.Package(wire), output.Destination, options));

        Assert.Contains("checksum", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.False(Directory.Exists(output.Destination));
        Assert.Empty(Directory.GetDirectories(output.Root, ".officeimo-archive-*"));
    }

    [Theory]
    [InlineData("x86-property-explicit-zero.7z")]
    [InlineData("arm-xz-method-id-in-7z.7z")]
    [InlineData("arm64-property-misaligned-three.7z")]
    public void DeclinesUnqualifiedCoderLayouts(string archive) {
        using var stream = new MemoryStream(Fixture(archive), writable: false);
        Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ListSevenZip(stream));
    }

    private static byte[] Fixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipBranchFilters", name));
}
