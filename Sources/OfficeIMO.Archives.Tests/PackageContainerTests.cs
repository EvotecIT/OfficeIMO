using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;

namespace OfficeIMO.Archives.Tests;

public sealed class PackageContainerTests {
    private const string CpioText = "independent cpio payload\n";

    [Theory]
    [InlineData("gnu.a", "gnu-very-long-payload-name.txt", "long GNU member\n", "symbol.o")]
    [InlineData("bsd.a", "bsd name with spaces.txt", "long BSD member\n", null)]
    public void ArProfilesResolveProducerNamesAndVerifyStoredPayloads(string fixture, string longName, string longText, string? objectMember) {
        using var input = File.OpenRead(PathFor(fixture));
        using var archive = ArchiveInspector.Open(input);
        Assert.Equal(ArchiveFormat.Ar, archive.Format);
        string[] expected = objectMember == null ? new[] { "short.txt", longName } : new[] { "short.txt", longName, objectMember };
        Assert.Equal(expected, archive.Entries.Select(entry => entry.RawName));
        var ordinals = new[] { 1, 0 };
        ArchiveReadPlan plan = archive.PlanRead(ordinals);
        Assert.Equal(longText.Length + "short ar member\n".Length, plan.SelectedBytes);
        Assert.Equal(plan.SelectedBytes, plan.DecodedBytes);
        Assert.Equal(plan.SelectedBytes, plan.CompressedPayloadBytes);
        using var batch = archive.ReadMembers(ordinals, plan.SelectedBytes);
        Assert.Equal(ordinals, batch.Members.Select(member => member.Entry.Ordinal));
        using var reader = new StreamReader(batch.Members[1].Content);
        Assert.Equal("short ar member\n", reader.ReadToEnd());
        using var destination = new MemoryStream();
        archive.CopyTo(1, destination);
        Assert.Equal(longText, Encoding.UTF8.GetString(destination.ToArray()));
        var result = archive.Verify(ordinals);
        Assert.All(result.Members, member => {
            Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
            Assert.Equal(ArchiveIntegrityChecks.Structure, member.IntegrityChecks);
        });
    }

    [Fact]
    public void ThinArReportsItsExternalFileBoundary() {
        var error = Assert.Throws<NotSupportedException>(() => ArchiveInspector.Open(PathFor("thin.a")));
        Assert.Contains("external files", error.Message);
    }

    [Theory]
    [InlineData("newc.cpio", false)]
    [InlineData("crc.cpio", true)]
    [InlineData("odc.cpio", false)]
    public void CpioProfilesExposeLinksAsMetadataAndExtractRegularPayloads(string fixture, bool checksummed) {
        string path = PathFor(fixture);
        using var archive = ArchiveInspector.Open(path);
        Assert.Equal(ArchiveFormat.Cpio, archive.Format);
        Assert.Equal(new[] { ".", "notes", "notes/message.txt", "other-name.txt", "notes/passive-link" },
            archive.Entries.Select(entry => entry.RawName));
        Assert.Equal(new string?[] { null, "notes", "notes/message.txt", "other-name.txt", "notes/passive-link" },
            archive.GetPortablePaths());
        var file = Assert.Single(archive.Entries, entry => entry.Kind == ArchiveEntryKind.File);
        var alias = Assert.Single(archive.Entries, entry => entry.Kind == ArchiveEntryKind.HardLink);
        Assert.Equal(file.RawName, alias.LinkTarget);
        Assert.False(alias.CanRead);
        var link = Assert.Single(archive.Entries, entry => entry.Kind == ArchiveEntryKind.SymbolicLink);
        Assert.Equal("message.txt", link.LinkTarget);
        Assert.False(link.CanRead);
        using (var content = new StreamReader(archive.OpenRead(file.Ordinal))) Assert.Equal(CpioText, content.ReadToEnd());
        var proof = Assert.Single(archive.Verify(new[] { file.Ordinal }).Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, proof.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure | (checksummed ? ArchiveIntegrityChecks.Checksum : ArchiveIntegrityChecks.None), proof.IntegrityChecks);

        using var output = new ArchiveFixtures();
        Assert.Throws<NotSupportedException>(() => ArchiveExtractor.Extract(path, output.Destination));
        Assert.False(Directory.Exists(output.Destination));
        string selected = file.RawName;
        var result = ArchiveExtractor.Extract(path, output.Destination, new() {
            AllowedFormats = new[] { ArchiveFormat.Cpio },
            IncludeFile = member => member == selected
        });
        Assert.Equal(selected, Assert.Single(result.Files).RelativePath);
        Assert.Equal(CpioText, File.ReadAllText(Path.Combine(output.Destination, selected)));
    }

    [Fact]
    public void CpioByteSumFailurePublishesNeitherCopyNorExtraction() {
        byte[] bytes = File.ReadAllBytes(PathFor("crc.cpio"));
        int payloadOffset = MarkerOffset(bytes, CpioText);
        bytes[payloadOffset] ^= 1;
        using var archive = ArchiveInspector.Open(new MemoryStream(bytes));
        int ordinal = Assert.Single(archive.Entries, entry => entry.Kind == ArchiveEntryKind.File).Ordinal;
        ArchiveMemberVerification outcome = Assert.Single(archive.Verify(new[] { ordinal }).Members);
        Assert.Equal(ArchiveVerificationStatus.Invalid, outcome.Status);
        Assert.Equal(payloadOffset, outcome.ErrorOffset);
        using var destination = new MemoryStream();
        destination.WriteByte(42);
        var error = Assert.Throws<ArchiveCorruptionException>(() => archive.CopyTo(ordinal, destination));
        Assert.Equal("cpio", error.Format);
        Assert.Equal(payloadOffset, error.Offset);
        Assert.Equal(new byte[] { 42 }, destination.ToArray());
        using var output = new ArchiveFixtures();
        string selected = archive.Entries[ordinal].RawName;
        Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.Extract(new MemoryStream(bytes), output.Destination,
            new() { IncludeFile = member => member == selected }));
        Assert.False(Directory.Exists(output.Destination));
    }

    [Fact]
    public void CpioInventoryAdmitsMetadataAndPhysicalWorkBeforeReadingMembers() {
        string path = PathFor("newc.cpio");
        var metadata = Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveInspector.Open(path, new() { MaxMetadataBytes = 1 }));
        Assert.Equal("MaxMetadataBytes", metadata.LimitName);
        var work = Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveInspector.Open(path, new() { MaxDecompressionWorkBytes = 109 }));
        Assert.Equal("MaxDecompressionWorkBytes", work.LimitName);
    }

    [Fact]
    public void CpioTrailerUsesStructuralWorkOutsideTheEntryCount() {
        var budget = new ArchiveOperationBudget(new() { MaxEntryCount = 5 });
        using var archive = ArchiveInspector.Open(PathFor("newc.cpio"), new() { MaxEntryCount = 5, OperationBudget = budget });
        Assert.Equal(5, archive.Entries.Count);
        Assert.Equal(5, budget.Usage.EntryCount);

        var exceeded = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ArchiveInspector.Open(PathFor("newc.cpio"), new() { MaxEntryCount = 4 }));
        Assert.Equal(nameof(ArchiveInspectionOptions.MaxEntryCount), exceeded.LimitName);
    }

    [Fact]
    public void EmptyCpioDirectoryWithNonzeroChecksumFailsBeforePublication() {
        byte[] bytes = File.ReadAllBytes(PathFor("crc.cpio"));
        Assert.Equal("00000000", Encoding.ASCII.GetString(bytes, 102, 8));
        bytes[109] = (byte)'1';
        var invalid = Assert.Throws<ArchiveCorruptionException>(() => ArchiveInspector.Open(new MemoryStream(bytes)));
        Assert.Equal(102, invalid.Offset);
        Assert.Contains("empty cpio record", invalid.Expected);

        using var output = new ArchiveFixtures();
        Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.Extract(new MemoryStream(bytes), output.Destination));
        Assert.False(Directory.Exists(output.Destination));
    }

    [Fact]
    public void CpioUnsafeMemberCannotPublishEvenWhenExcluded() {
        byte[] bytes = File.ReadAllBytes(PathFor("newc.cpio"));
        int offset = MarkerOffset(bytes, "other-name.txt");
        Encoding.ASCII.GetBytes("../").CopyTo(bytes, offset);
        using var output = new ArchiveFixtures();
        Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.Extract(new MemoryStream(bytes), output.Destination, new() {
            IncludeFile = _ => false
        }));
        Assert.False(Directory.Exists(output.Destination));
    }

    [Theory]
    [InlineData("debian.deb", "debian.deb::data.tar.gz::usr/share/officeimo/fixture.txt", "Debian control and data members stay inert.")]
    [InlineData("crc.cpio", "crc.cpio::other-name.txt", "independent cpio payload")]
    public void RegisteredArchiveReaderProjectsPackagePayloadVirtualPaths(string fixture, string virtualPath, string text) {
        var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();
        using var input = File.OpenRead(PathFor(fixture));
        var chunks = reader.Enumerate(input, fixture, new() { ComputeHashes = false }).ToArray();
        Assert.Contains(chunks, chunk => chunk.Location.Path == virtualPath && chunk.Text.Contains(text));
    }

    private static string PathFor(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentPackages", name);

    private static int MarkerOffset(byte[] input, string marker) {
        byte[] bytes = Encoding.ASCII.GetBytes(marker);
        for (int index = 0; index <= input.Length - bytes.Length; index++)
            if (input.Skip(index).Take(bytes.Length).SequenceEqual(bytes)) return index;
        throw new InvalidOperationException("The independent fixture does not contain the expected marker.");
    }
}
