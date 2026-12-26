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
    [InlineData("native-ppc.7z", "ppc.bin", ArchiveCompression.Stored)]
    [InlineData("p7zip-ppc.7z", "ppc.bin", ArchiveCompression.Lzma2)]
    [InlineData("native-armt.7z", "armt.bin", ArchiveCompression.Stored)]
    [InlineData("p7zip-armt.7z", "armt.bin", ArchiveCompression.Lzma2)]
    [InlineData("native-ia64.7z", "ia64.bin", ArchiveCompression.Stored)]
    [InlineData("p7zip-ia64.7z", "ia64.bin", ArchiveCompression.Lzma2)]
    [InlineData("native-sparc.7z", "sparc.bin", ArchiveCompression.Stored)]
    [InlineData("p7zip-sparc.7z", "sparc.bin", ArchiveCompression.Lzma2)]
    [InlineData("native-riscv.7z", "riscv.bin", ArchiveCompression.Stored)]
    [InlineData("native-riscv-wrap.7z", "riscv.bin", ArchiveCompression.Stored)]
    [InlineData("native-ppc-only.7z", "ppc.bin", ArchiveCompression.Stored)]
    public void ReadsAndVerifiesNativeFilteredFolders(string archive, string source, ArchiveCompression compression) {
        byte[] expected = Fixture(source);
        byte[] wire = Fixture(archive);
        Assert.Equal(expected, Assert.Single(ArchiveFormatReader.ReadSevenZip(wire)).Data);

        using var stream = new MemoryStream(wire, writable: false);
        using var inspection = ArchiveReader.Open(stream);
        ArchiveEntry member = Assert.Single(inspection.Entries);
        Assert.Equal(source, member.RawName);
        Assert.Equal(compression, member.Compression);
        ArchiveMemberVerification outcome = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, outcome.Status);
        using var copy = new MemoryStream();
        inspection.CopyTo(member.Ordinal, copy);
        Assert.Equal(expected, copy.ToArray());
    }

    [Fact]
    public void RestoresEncryptedThumbInstructionsWithoutACompressionCoder() {
        using var source = new MemoryStream(Fixture("native-armt-aes.7z"), writable: false);
        using var reader = ArchiveReader.Open(source, new ArchiveReaderOptions { Password = "filtered" });
        using var output = new MemoryStream();
        reader.CopyTo(0, output);
        Assert.Equal(Fixture("armt.bin"), output.ToArray());
    }

    [Fact]
    public void RejectsAnOddRiscVStartBeforeReadingPayloads() {
        byte[] wire = Fixture("native-riscv-wrap.7z");
        SevenZipArchiveTests.RewriteNextHeader(wire, (bytes, start) => {
            int property = Array.IndexOf(bytes, (byte)0xfe, start);
            Assert.True(property >= start);
            bytes[property] = 0xff;
        });
        using var source = new MemoryStream(wire, writable: false);
        Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ListSevenZip(source));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(4)]
    public void ContinuesAnInstructionAcrossUnselectedSolidMemberBytes(int operandPrefix) {
        byte[] wire = Fixture($"x86-solid-boundary-{operandPrefix}.7z");
        byte[] expected = Fixture("x86.bin").Skip(1 + operandPrefix).ToArray();
        var options = new ArchiveExtractionOptions { IncludeFile = path => path == "b-end.bin" };
        using var output = new ArchiveFixtures();

        ArchiveExtractionResult extraction = ArchiveReader.Extract(output.Package(wire), output.Destination, options);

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

        var error = Assert.Throws<OfficeInvalidFileException>(() =>
            ArchiveReader.Extract(output.Package(wire), output.Destination, options));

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

    [Theory]
    [InlineData(ArchiveBranchFilter.X86, "x86-overlap", "x86-overlap-copy")]
    [InlineData(ArchiveBranchFilter.Arm, "arm", "arm-copy")]
    [InlineData(ArchiveBranchFilter.Arm64, "arm64", "native-arm64")]
    [InlineData(ArchiveBranchFilter.PowerPC, "ppc", "native-ppc")]
    [InlineData(ArchiveBranchFilter.IA64, "ia64", "native-ia64")]
    [InlineData(ArchiveBranchFilter.ArmThumb, "armt", "native-armt")]
    [InlineData(ArchiveBranchFilter.Sparc, "sparc", "native-sparc")]
    [InlineData(ArchiveBranchFilter.RiscV, "riscv", "native-riscv")]
    public void SolidCopyMatchesProducerBytesAcrossAMemberSplit(ArchiveBranchFilter filter, string input, string reference) {
        byte[] source = Fixture(input + ".bin");
        byte[] expected = Fixture(reference + ".7z").Skip(32).Take(source.Length).ToArray();
        byte[] first = source.Take(5).ToArray(), second = source.Skip(5).ToArray();
        using var output = new MemoryStream();
        var options = new SevenZipArchiveWriterOptions {
            Compression = ArchiveCompression.Stored, BranchFilter = filter, Solid = true, LeaveOpen = true
        };
        using (var writer = ArchiveWriter.Create(output, ArchiveFormat.SevenZip, options)) {
            writer.Add(ArchiveWriteEntry.File("first", first));
            writer.Add(ArchiveWriteEntry.File("second", second));
        }

        Assert.Equal(expected, output.ToArray().Skip(32).Take(source.Length).ToArray());
        using var reader = ArchiveReader.Open(output);
        using var selected = new MemoryStream();
        reader.CopyTo(1, selected);
        Assert.Equal(second, selected.ToArray());
    }

    [Theory]
    [InlineData(ArchiveCompression.Lzma, null)]
    [InlineData(ArchiveCompression.Lzma2, "filtered")]
    public void IndependentFoldersRestartTheFilterBeforeCompression(ArchiveCompression compression, string? password) {
        byte[] instructions = Fixture("riscv.bin");
        byte[] source = Enumerable.Range(0, 1700).SelectMany(_ => instructions).ToArray();
        using var output = new MemoryStream();
        var options = new SevenZipArchiveWriterOptions {
            BranchFilter = ArchiveBranchFilter.RiscV, Compression = compression, Password = password, CompressHeader = true, LeaveOpen = true
        };
        using (var writer = ArchiveWriter.Create(output, ArchiveFormat.SevenZip, options)) {
            writer.Add(ArchiveWriteEntry.File("one", source));
            writer.Add(ArchiveWriteEntry.File("two", source));
        }
        using var reader = ArchiveReader.Open(output, new ArchiveReaderOptions { Password = password });
        using var selected = new MemoryStream();
        reader.CopyTo(1, selected);
        Assert.Equal(source, selected.ToArray());
    }

    private static byte[] Fixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipBranchFilters", name));
}
