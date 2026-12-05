using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class BinaryCpioTests {
    [Theory]
    [InlineData("gnu-bin-le.cpio")]
    [InlineData("gnu-bin-be.cpio")]
    public void NativeBinaryCpioPreservesNamesLinkedMetadataAndSelectedContents(string fixture) {
        string path = Fixture(fixture);
        using var archive = ArchiveInspector.Open(path);
        Assert.Equal(ArchiveFormat.Cpio, archive.Format);
        Assert.Equal(new[] { "d", "d/ab", "empty", "even", "sym", "oddlink", "hard" },
            archive.Entries.Select(entry => entry.RawName));
        Assert.Equal(new[] { ArchiveEntryKind.Directory, ArchiveEntryKind.File, ArchiveEntryKind.File, ArchiveEntryKind.File,
            ArchiveEntryKind.SymbolicLink, ArchiveEntryKind.SymbolicLink, ArchiveEntryKind.HardLink },
            archive.Entries.Select(entry => entry.Kind));
        Assert.All(archive.Entries, entry => Assert.Equal(DateTimeOffset.FromUnixTimeSeconds(0x12345678), entry.LastWriteTime));
        Assert.Equal("d/ab", archive.Entries[4].LinkTarget);
        Assert.Equal("empty", archive.Entries[5].LinkTarget);
        Assert.Equal("d/ab", archive.Entries[6].LinkTarget);
        Assert.All(archive.Entries.Skip(4), entry => Assert.False(entry.CanRead));

        int[] selected = { 3, 1, 2 };
        ArchiveReadPlan plan = archive.PlanRead(selected);
        Assert.Equal(5, plan.SelectedBytes);
        Assert.Equal(5, plan.CompressedPayloadBytes);
        using var read = archive.ReadMembers(selected, plan.SelectedBytes);
        Assert.Equal(selected, read.Members.Select(member => member.Entry.Ordinal));
        Assert.Equal(new byte[] { 69, 70 }, Bytes(read.Members[0].Content));
        Assert.Equal(new byte[] { 65, 0, 66 }, Bytes(read.Members[1].Content));
        Assert.Empty(Bytes(read.Members[2].Content));

        using var output = new ArchiveFixtures();
        var result = ArchiveExtractor.Extract(path, output.Destination, new() { IncludeFile = name => name == "d/ab" });
        Assert.Equal("d/ab", Assert.Single(result.Files).RelativePath);
        Assert.Equal(new byte[] { 65, 0, 66 }, File.ReadAllBytes(Path.Combine(output.Destination, "d", "ab")));
        Assert.False(File.Exists(Path.Combine(output.Destination, "hard")));
    }

    [Theory]
    [InlineData("gnu-bin-le-wide.cpio")]
    [InlineData("gnu-bin-be-wide.cpio")]
    public void BinaryCpioCombinesTheHighAndLowFileSizeWords(string fixture) {
        using var archive = ArchiveInspector.Open(Fixture(fixture));
        var entry = Assert.Single(archive.Entries);
        Assert.Equal("wide", entry.RawName);
        Assert.Equal(65539, entry.Length);
        using var copy = new MemoryStream();
        archive.CopyTo(entry.Ordinal, copy);
        using var sha = SHA256.Create();
        Assert.Equal("72c4633e2adc884c3965eddd157448bc0fdab0514e4acd06953c922bbdd596b3",
            BitConverter.ToString(sha.ComputeHash(copy.ToArray())).Replace("-", "").ToLowerInvariant());
        var proof = Assert.Single(archive.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, proof.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure, proof.IntegrityChecks);
    }

    [Theory]
    [InlineData("mtime-upper-bit-le.cpio", 2147483648L)]
    [InlineData("mtime-upper-bit-be.cpio", 4294967295L)]
    public void BinaryCpioModificationTimeIsUnsigned(string fixture, long seconds) {
        using var archive = ArchiveInspector.Open(Fixture(fixture));
        Assert.Equal(DateTimeOffset.FromUnixTimeSeconds(seconds), Assert.Single(archive.Entries).LastWriteTime);
    }

    [Fact]
    public void BinaryCpioAlignmentOctetsDoNotEnterThePayload() {
        using var archive = ArchiveInspector.Open(Fixture("nonzero-record-padding.cpio"));
        var entry = Assert.Single(archive.Entries);
        using var content = archive.OpenRead(entry.Ordinal);
        Assert.Equal("XYZ", Encoding.ASCII.GetString(Bytes(content)));
    }

    [Fact]
    public void BinaryCpioAllowsExtraTerminalNulsOnAnOrdinaryName() {
        using var archive = ArchiveInspector.Open(Fixture("duplicate-member-nul.cpio"));
        var entry = Assert.Single(archive.Entries);
        Assert.Equal("ab", entry.RawName);
        using var content = archive.OpenRead(entry.Ordinal);
        Assert.Equal("XYZ", Encoding.ASCII.GetString(Bytes(content)));
    }

    [Theory]
    [InlineData("IndependentRar5/zero-prefixed.sfx", nameof(ArchiveFormat.Rar5), "notes/señal.txt")]
    [InlineData("IndependentSevenZipEnvelope/prefix/inert-prepended.sfx.bin", nameof(ArchiveFormat.SevenZip), "a-data.bin")]
    public void ImplausibleBinaryMagicDoesNotHideAnExistingPrefixedArchive(string fixture, string formatName, string name) {
        ArchiveFormat format = ArchiveTestFormats.Named(formatName);
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", fixture);
        byte[] source = File.ReadAllBytes(path);
        Array.Clear(source, 0, 26);
        source[0] = 0xc7;
        source[1] = 0x71;
        using var input = new MemoryStream(source);
        using var archive = ArchiveInspector.Open(input, new() { MaxSevenZipPrefixBytes = 4096 });
        Assert.Equal(format, archive.Format);
        var member = Assert.Single(archive.Entries, entry => entry.RawName == name);
        var proof = Assert.Single(archive.Verify(new[] { member.Ordinal }).Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, proof.Status);
    }

    [Theory]
    [InlineData("file-size-sign-bit.cpio", 22)]
    [InlineData("switched-word-order.cpio", 34)]
    [InlineData("missing-name-nul.cpio", 26)]
    [InlineData("truncated-name-padding.cpio", 29)]
    [InlineData("truncated-payload-padding.cpio", 33)]
    [InlineData("truncated-trailer-padding.cpio", 71)]
    [InlineData("duplicate-terminal-nul.cpio", 54)]
    public void MalformedBinaryCpioReportsAContainerOffset(string fixture, long offset) {
        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveInspector.Open(Fixture(fixture)));
        Assert.Equal("cpio", error.Format);
        Assert.Equal(offset, error.Offset);
    }

    private static string Fixture(string name) =>
        Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentPackages", name);

    private static byte[] Bytes(Stream source) {
        using var copy = new MemoryStream();
        source.CopyTo(copy);
        return copy.ToArray();
    }
}
