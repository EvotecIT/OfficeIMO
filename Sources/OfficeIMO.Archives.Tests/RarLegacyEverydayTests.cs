using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class RarLegacyEverydayTests {
    private const string MixedVolumes = "a.txt:895ad780181a b.bin:f3946b3e48cd d-empty.txt:e3b0c44298fc dir/c.txt:ddd7226c9750 e-tiny.txt:36d25d3d80f8 f.txt:8f2c8c11f369";
    private const string ZeroTail = "q0:0c4e6a9322ec q1:fd8122e29271 q2:b0943d696fbf q3:19d213de86a8 q4:96757066e390 q5:a668a848e844 q6:e3b0c44298fc q7:9b79d79718b5 q8:2ba62a20c8d7 q9:ec34f1fb7c99";

    [Theory]
    [InlineData("distances", "far.bin:e467fe476cc0")]
    [InlineData("solid-distance-1m", "a:814cfed862ff b:d4a83a5b2315")]
    [InlineData("dictionary-256k-edge", "a:a398ae2d8292")]
    [InlineData("solid-interleaved", "a:064deba46144 b:43b2061e60d4 em:e3b0c44298fc st:8ede84318be3")]
    public void ReadsDistancesUpToTheWholeDictionary(string fixture, string expected) {
        using var archive = ArchiveReader.Open(Fixture(fixture + ".rar"));
        Assert.Equal(expected, Digests(archive));
    }

    [Theory]
    [InlineData("dictionary-256k-past-edge", 0)]
    [InlineData("solid-first-code-small", 1)]
    public void RejectsDistancesBeyondTheGroupsDictionary(string fixture, int ordinal) {
        using var archive = ArchiveReader.Open(Fixture(fixture + ".rar"));
        Assert.Throws<OfficeInvalidFileException>(() => archive.CopyTo(ordinal, Stream.Null));
    }

    [Fact]
    public void HoldsTheHistoryToTheWindowLimit() {
        using var archive = ArchiveReader.Open(Fixture("distances.rar"), new ArchiveReaderOptions { MaxWindowBytes = 1 << 20 });
        var limit = Assert.Throws<OfficeLimitExceededException>(() => archive.CopyTo(0, Stream.Null));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxWindowBytes), limit.LimitName);
    }

    [Fact]
    public void ACommentOverTheWindowLimitDoesNotStopTheArchive() {
        string[] paths = Enumerable.Range(1, 3).Select(part => Fixture("service-X.part0" + part + ".rar")).ToArray();
        using (var archive = ArchiveReader.Open(paths)) Assert.NotNull(archive.Comment);
        using var limited = ArchiveReader.Open(paths, new ArchiveReaderOptions { MaxWindowBytes = 1 });
        Assert.Null(limited.Comment);
        Assert.Equal(4, limited.Entries.Count(entry => entry.Kind == ArchiveEntryKind.File));
    }

    [Theory]
    [InlineData("Vn0.part0", 5, 2, MixedVolumes)]
    [InlineData("Vsh0.part0", 5, 2, MixedVolumes)]
    [InlineData("zero-tail.part", 7, 1, ZeroTail)]
    [InlineData("zero-tail-sp.part", 7, 1, ZeroTail)]
    [InlineData("service-X.part0", 3, 0, "p1:747130e6e49a p2:122ad3ee9036 p3:3608bca1e44e p4:e3c5bb3795ee")]
    public void ReadsVolumeSetsWithMixedMembers(string stem, int volumes, int links, string expected) {
        string[] paths = Enumerable.Range(1, volumes).Select(part => Fixture(stem + part + ".rar")).ToArray();
        using var archive = ArchiveReader.Open(paths, new ArchiveReaderOptions { Password = "secret" });
        Assert.Equal(expected, Digests(archive));
        Assert.Equal(links, archive.Entries.Count(entry => entry.Kind == ArchiveEntryKind.SymbolicLink && entry.LinkTarget != null));

        using var fixtures = new ArchiveFixtures();
        var result = ArchiveReader.Extract(paths, fixtures.Destination,
            new ArchiveExtractionOptions { Password = "secret", Links = ArchiveExtractionLink.Skip });
        Assert.Equal(expected.Split(' ').Length, result.Files.Count);
    }

    [Fact]
    public void AcceptsOnlyZerosAfterAVolumeThatIsNotTheLast() {
        byte[][] volumes = Enumerable.Range(1, 7).Select(part => File.ReadAllBytes(Fixture($"zero-tail.part{part}.rar"))).ToArray();
        volumes[5][volumes[5].Length - 1] = 1;
        Assert.Throws<OfficeInvalidFileException>(() => Open(volumes));
        volumes[5][volumes[5].Length - 1] = 0;
        volumes[6] = volumes[6].Concat(new byte[1]).ToArray();
        Assert.Throws<OfficeInvalidFileException>(() => Open(volumes));
    }

    [Fact]
    public void AFilteredMemberStopsOnlyItsOwnSolidGroup() {
        const int mainEnd = 20;
        byte[] solid = File.ReadAllBytes(Fixture("solid-distance-1m.rar"));
        byte[] filtered = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "general-v29", "control-vm-marker.rar"));
        int second = mainEnd + BitConverter.ToUInt16(solid, mainEnd + 5) + BitConverter.ToInt32(solid, mainEnd + 7);
        // The filtered member starts a new group, so the last member now depends on it. Its end record has seven bytes.
        byte[] combined = solid.Take(second).Concat(filtered.Skip(mainEnd).Take(filtered.Length - mainEnd - 7)).Concat(solid.Skip(second)).ToArray();
        using var archive = ArchiveReader.Open(new MemoryStream(combined));

        archive.CopyTo(0, Stream.Null);
        var filter = Assert.ThrowsAny<NotSupportedException>(() => archive.CopyTo(1, Stream.Null));
        Assert.Contains("filter", filter.Message, StringComparison.Ordinal);
        var dependent = Assert.ThrowsAny<NotSupportedException>(() => archive.CopyTo(2, Stream.Null));
        Assert.Contains(archive.Entries[1].Path, dependent.Message, StringComparison.Ordinal);
        Assert.Contains("filter", dependent.Message, StringComparison.Ordinal);
        Assert.Equal(new[] { ArchiveVerificationStatus.Verified, ArchiveVerificationStatus.Unsupported, ArchiveVerificationStatus.Unsupported },
            archive.Verify().Members.Select(member => member.Status));
    }

    private static void Open(byte[][] volumes) {
        using var archive = ArchiveReader.Open(volumes.Select(volume => (Stream)new MemoryStream(volume)).ToArray());
    }

    /// <summary>Lists every file by path with the start of its SHA-256.</summary>
    private static string Digests(ArchiveReader archive) => string.Join(" ", archive.Entries
        .Where(entry => entry.Kind == ArchiveEntryKind.File).OrderBy(entry => entry.Path, StringComparer.Ordinal).Select(entry => {
            using var output = new MemoryStream();
            archive.CopyTo(entry.Ordinal, output);
            using var sha = SHA256.Create();
            return entry.Path + ":" + string.Concat(sha.ComputeHash(output.ToArray()).Take(6).Select(value => value.ToString("x2")));
        }));

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "everyday", name);
}
