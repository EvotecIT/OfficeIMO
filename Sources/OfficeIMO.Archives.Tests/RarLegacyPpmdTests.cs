using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class RarLegacyPpmdTests {
    private const string Codes = "codes.txt:f68196cf6c3a", ThenLz = "then-lz.txt:0eae03044984", NewModel = "new-model.txt:ddae01a5a6ab";
    private const string Group = Codes + " " + ThenLz + " " + NewModel;

    // The solid group continues a model across members and blocks, changes to LZ and back to a new model, and uses every escape code.
    [Theory]
    [InlineData("literal-v29/forced-ppm.rar", 1, "PAYLOAD.BIN:2d66fbf2e340")]
    [InlineData("ppmd/keep-table.rar", 1, "k.txt:ccbe28aebe0a")]
    [InlineData("ppmd/solid.rar", 1, Group)]
    [InlineData("ppmd/password.rar", 1, Group)]
    [InlineData("ppmd/split.part", 3, Group)]
    public void ReadsPpmdMembersThroughEveryPath(string name, int volumes, string expected) {
        string[] paths = volumes == 1 ? new[] { Fixture(name) }
            : Enumerable.Range(1, volumes).Select(part => Fixture(name + part + ".rar")).ToArray();
        using (var archive = ArchiveReader.Open(paths, new ArchiveReaderOptions { Password = "secret" })) {
            // The last member first: the reader has to decode the members before it.
            Assert.EndsWith(Digest(archive, archive.Entries.Count - 1), expected, StringComparison.Ordinal);
            Assert.Equal(expected, string.Join(" ", archive.Entries.Select(entry => Digest(archive, entry.Ordinal))));
            Assert.All(archive.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        }
        using var fixtures = new ArchiveFixtures();
        ArchiveReader.Extract(paths, fixtures.Destination, new ArchiveExtractionOptions { Password = "secret" });
        Assert.Equal(expected, string.Join(" ", expected.Split(' ').Select(member => {
            string file = member.Split(':')[0];
            using Stream content = File.OpenRead(Path.Combine(fixtures.Destination, file));
            return file + ":" + Digest(content);
        })));
    }

    // A few bits mean nothing to a decoder: the model size, the end of each range coder and the bytes after the end code.
    [Fact]
    public void DamagedPpmdDataNeverPassesUnnoticed() {
        byte[] source = File.ReadAllBytes(Fixture("ppmd/solid.rar"));
        int first = 20 + BitConverter.ToUInt16(source, 25), length = BitConverter.ToInt32(source, 27), rejected = 0, tried = 0;
        for (int bit = 0; bit < 8 * length; bit += 3, tried++) {
            byte[] damaged = (byte[])source.Clone();
            damaged[first + bit / 8] ^= (byte)(1 << bit % 8);
            using var archive = ArchiveReader.Open(new MemoryStream(damaged, writable: false));
            try {
                Assert.Equal(Codes, Digest(archive, 0));
            } catch (Exception error) when (error is OfficeInvalidFileException or OfficeLimitExceededException or NotSupportedException) {
                rejected++;
            }
        }
        Assert.InRange(rejected, tried * 9 / 10, tried);
    }

    [Theory]
    [InlineData(0x80 | 0x40 | 0x03, "no earlier block")] // Continues a model at the start of an independent member.
    [InlineData(0x80 | 0x60, "model order")]
    public void RefusesAnUnusableFirstHeader(int header, string reason) {
        byte[] source = File.ReadAllBytes(Fixture("literal-v29/forced-ppm.rar"));
        source[20 + BitConverter.ToUInt16(source, 25)] = (byte)header;
        using var archive = ArchiveReader.Open(new MemoryStream(source, writable: false));
        var member = Assert.Single(archive.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Invalid, member.Status);
        Assert.Contains(reason, member.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ModelMemoryAndCancellationAreObserved() {
        const long memory = 15 * 1024 * 1024;
        string path = Fixture("literal-v29/forced-ppm.rar");
        using (var limited = ArchiveReader.Open(path, new ArchiveReaderOptions { MaxWindowBytes = memory - 1 })) {
            var failure = Assert.Throws<OfficeLimitExceededException>(() => limited.CopyTo(0, Stream.Null));
            Assert.Equal(nameof(ArchiveReaderOptions.MaxWindowBytes), failure.LimitName);
        }
        using var archive = ArchiveReader.Open(path, new ArchiveReaderOptions { MaxWindowBytes = memory });
        archive.CopyTo(0, Stream.Null);
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => archive.CopyTo(0, Stream.Null, cancelled.Token));
    }

    // Data decrypted with the wrong key can look like a PPMd block: one that continues a model and one with a 15 MiB model.
    [Theory]
    [InlineData("wrong17")]
    [InlineData("wrong25")]
    public void AWrongPasswordIsReportedAsOne(string password) {
        using var archive = ArchiveReader.Open(Fixture("ppmd/password.rar"), new ArchiveReaderOptions { Password = password });
        var failure = Assert.Throws<OfficePasswordException>(() => archive.CopyTo(0, Stream.Null));
        Assert.Equal(OfficePasswordFailureReason.Incorrect, failure.Reason);
    }

    [Theory]
    [InlineData("secret", 1024 * 1024 - 1)]
    [InlineData("wrong18", 64 * 1024 * 1024)] // Looks like a block with a 142 MiB model.
    public void AnEncryptedMemberKeepsTheModelLimitAsItsFailure(string password, long window) {
        using var archive = ArchiveReader.Open(Fixture("ppmd/password.rar"), new ArchiveReaderOptions { Password = password, MaxWindowBytes = window });
        var failure = Assert.Throws<OfficeLimitExceededException>(() => archive.CopyTo(0, Stream.Null));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxWindowBytes), failure.LimitName);
        Assert.Equal(window, failure.Limit);
        Assert.Contains("wrong password", failure.Message, StringComparison.Ordinal);
    }

    private static string Digest(ArchiveReader archive, int ordinal) {
        using var output = new MemoryStream();
        archive.CopyTo(ordinal, output);
        output.Position = 0;
        return archive.Entries[ordinal].Path + ":" + Digest(output);
    }

    private static string Digest(Stream content) {
        using var sha = SHA256.Create();
        return string.Concat(sha.ComputeHash(content).Take(6).Select(value => value.ToString("x2")));
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", name.Replace('/', Path.DirectorySeparatorChar));
}
