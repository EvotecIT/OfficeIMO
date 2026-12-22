using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Archives.Tests;

public sealed class SevenZipAesWriterTests {
    private const string Password = "Orbit!Fixture";
    private const string Marker = "plaintext-marker-that-must-not-appear";
    private static readonly byte[] Text = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat(Marker + "\n", 400)));
    private static readonly byte[] Odd = Enumerable.Range(0, 1037).Select(index => (byte)(index * 7)).ToArray();

    private static ArchiveWriteEntry[] Entries() => new[] {
        ArchiveWriteEntry.File("docs/text.txt", Text),
        ArchiveWriteEntry.Directory("docs/empty"),
        ArchiveWriteEntry.File("docs/zero.bin", Array.Empty<byte>()),
        ArchiveWriteEntry.File("docs/odd.bin", Odd)
    };

    [Theory]
    [InlineData(ArchiveCompression.Stored, false)]
    [InlineData(ArchiveCompression.Stored, true)]
    [InlineData(ArchiveCompression.Lzma2, false)]
    [InlineData(ArchiveCompression.Lzma2, true)]
    [InlineData(ArchiveCompression.Lzma, false)]
    public void EncryptedFoldersReadBackOnlyWithThePassword(ArchiveCompression method, bool solid) {
        byte[] archive = Write(new SevenZipArchiveWriterOptions { Compression = method, Solid = solid, Password = Password });
        Assert.False(Contains(archive, Encoding.UTF8.GetBytes(Marker)));

        using (var inspection = ArchiveReader.Open(new MemoryStream(archive, writable: false), new ArchiveReaderOptions { Password = Password })) {
            IReadOnlyList<ArchiveEntryData> files = inspection.ReadFiles();
            Assert.Equal(new[] { "docs/text.txt", "docs/zero.bin", "docs/odd.bin" }, files.Select(file => file.Entry.Path));
            Assert.Equal(Text, files[0].Bytes.ToArray());
            Assert.Empty(files[1].Bytes.ToArray());
            Assert.Equal(Odd, files[2].Bytes.ToArray());
            Assert.All(inspection.Verify().Members.Where(member => member.Entry.Length != 0), member => {
                Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
                Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, member.IntegrityChecks);
            });
        }

        using (var missing = ArchiveReader.Open(new MemoryStream(archive, writable: false))) {
            ArchiveEntry text = missing.Entries[0];
            Assert.Equal("docs/text.txt", text.Path);
            Assert.Equal(SevenZip.SevenZipAes.PasswordRequired, text.Diagnostic?.Code);
            Assert.Equal(OfficePasswordFailureReason.Required, Assert.Throws<OfficePasswordException>(() => missing.OpenRead(text.Ordinal)).Reason);
        }

        using (var wrong = ArchiveReader.Open(new MemoryStream(archive, writable: false), new ArchiveReaderOptions { Password = "KnownWrong" })) {
            Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() => wrong.ReadFiles()).Reason);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EncryptedHeaderHidesNamesUntilThePasswordIsSupplied(bool compressHeader) {
        byte[] archive = Write(new SevenZipArchiveWriterOptions {
            Compression = ArchiveCompression.Lzma2, Password = Password, EncryptHeader = true, CompressHeader = compressHeader
        });
        Assert.False(Contains(archive, Encoding.Unicode.GetBytes("docs/text.txt")));

        Assert.Equal(OfficePasswordFailureReason.Required, Assert.Throws<OfficePasswordException>(() => ArchiveReader.Open(new MemoryStream(archive, writable: false))).Reason);
        Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() => ArchiveReader.Open(new MemoryStream(archive, writable: false),
            new ArchiveReaderOptions { Password = "KnownWrong" })).Reason);

        using var inspection = ArchiveReader.Open(new MemoryStream(archive, writable: false), new ArchiveReaderOptions { Password = Password });
        Assert.Equal(new[] { "docs/text.txt", "docs/empty", "docs/zero.bin", "docs/odd.bin" }, inspection.Entries.Select(entry => entry.Path));
        Assert.Equal(Odd, inspection.ReadFiles(entry => entry.Path == "docs/odd.bin").Single().Bytes.ToArray());
    }

    [Fact]
    public void EncryptedOutputIsRepeatableOnlyWithAFixedIvSource() {
        SevenZipArchiveWriterOptions Options(Action<byte[]>? ivSource) => new() {
            Compression = ArchiveCompression.Lzma2, Solid = true, Password = Password, EncryptHeader = true, CompressHeader = true,
            InitializationVectorSource = ivSource
        };
        Action<byte[]> Counter() {
            byte next = 0;
            return iv => { for (int index = 0; index < iv.Length; index++) iv[index] = (byte)(next + index); next += 0x10; };
        }

        byte[] pinned = Write(Options(Counter()));
        Assert.Equal(pinned, Write(Options(Counter())));
        Assert.NotEqual(Write(Options(null)), Write(Options(null)));
        using var sha = SHA256.Create();
        Assert.Equal("c1fbaba235fa83fd0ca0b4d19b61483f7b4ad845dff9b4cb9078ac380d1959c4",
            BitConverter.ToString(sha.ComputeHash(pinned)).Replace("-", "").ToLowerInvariant());
    }

    [Fact]
    public void PasswordOptionsAreValidatedWhenTheWriterIsCreated() {
        Assert.Throws<ArgumentException>(() => ArchiveWriter.Create(new MemoryStream(), ArchiveFormat.SevenZip,
            new SevenZipArchiveWriterOptions { EncryptHeader = true }));
        Assert.Throws<ArgumentException>(() => ArchiveWriter.Create(new MemoryStream(), ArchiveFormat.SevenZip,
            new SevenZipArchiveWriterOptions { Password = new string('p', 125) }));

        // The longest accepted password and the empty password are both readable, and empty is not the same as none.
        foreach (string password in new[] { new string('p', 124), "" }) {
            byte[] archive = Write(new SevenZipArchiveWriterOptions { Password = password });
            using var inspection = ArchiveReader.Open(new MemoryStream(archive, writable: false), new ArchiveReaderOptions { Password = password });
            Assert.Equal(Odd, inspection.ReadFiles(entry => entry.Path == "docs/odd.bin").Single().Bytes.ToArray());
        }
    }

    [Theory]
    [InlineData(ArchiveCompression.Lzma)]
    [InlineData(ArchiveCompression.Lzma2)]
    public void CompressedContentStopsAtTheOutputLimitWhileItIsStaged(ArchiveCompression compression) {
        var random = new byte[4096];
        new Random(7).NextBytes(random);
        int folders = 0;
        // Each folder asks for its own vector, so the count shows how far the writer got.
        ArchiveWriter writer = ArchiveWriter.Create(new MemoryStream(), ArchiveFormat.SevenZip, new SevenZipArchiveWriterOptions {
            Compression = compression, Password = "secret", MaxOutputBytes = 1024,
            InitializationVectorSource = iv => { folders++; Array.Clear(iv, 0, iv.Length); }
        });
        writer.Add(ArchiveWriteEntry.File("one.bin", random));
        writer.Add(ArchiveWriteEntry.File("two.bin", random));
        Assert.Equal(nameof(OfficeOutputOptions.MaxOutputBytes), Assert.Throws<OfficeLimitExceededException>(() => writer.Complete()).LimitName);
        Assert.Equal(1, folders);
    }

    private static byte[] Write(SevenZipArchiveWriterOptions options) {
        using var output = new MemoryStream();
        TestArchives.Write(ArchiveFormat.SevenZip, output, Entries(), options);
        return output.ToArray();
    }

    private static bool Contains(byte[] haystack, byte[] needle) {
        for (int start = 0; start + needle.Length <= haystack.Length; start++) {
            if (haystack.AsSpan(start, needle.Length).SequenceEqual(needle)) return true;
        }
        return false;
    }
}
