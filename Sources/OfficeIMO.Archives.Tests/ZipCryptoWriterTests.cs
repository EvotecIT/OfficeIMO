namespace OfficeIMO.Archives.Tests;

public sealed class ZipCryptoWriterTests {
    private const string Password = "correct horse";
    private static readonly DateTimeOffset Modified = new(2026, 3, 4, 13, 37, 42, TimeSpan.Zero);

    [Theory]
    [InlineData(false, ArchiveCompression.Stored)]
    [InlineData(false, ArchiveCompression.Deflate)]
    [InlineData(true, ArchiveCompression.Stored)]
    [InlineData(true, ArchiveCompression.Deflate)]
    public void MembersCarryTheCheckByteForTheirModeAndReadBack(bool descriptors, ArchiveCompression compression) {
        byte[] content = Enumerable.Range(0, 200_000).Select(value => (byte)(value * value >> 7)).ToArray();
        using var output = new ZipArchiveWriterTests.NonSeekableWriteStream();
        TestArchives.Write(ArchiveFormat.Zip, output, new[] {
            ArchiveWriteEntry.File("bytes.bin", content, Modified),
            ArchiveWriteEntry.File("stream.bin", () => new MemoryStream(content), Modified),
            ArchiveWriteEntry.File("empty.bin", Array.Empty<byte>(), Modified),
            ArchiveWriteEntry.File("empty-stream.bin", () => new MemoryStream(), Modified)
        }, Options(compression, descriptors));
        byte[] archive = output.ToArray();

        using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(archive), new ArchiveReaderOptions { Password = Password });
        var headers = new HashSet<string>();
        foreach (ArchiveEntry entry in reader.Entries) {
            byte[] expected = entry.RawName!.StartsWith("empty", StringComparison.Ordinal) ? Array.Empty<byte>() : content;
            using Stream member = reader.OpenRead(entry.Ordinal);
            using var copy = new MemoryStream();
            member.CopyTo(copy);
            Assert.Equal(expected, copy.ToArray());

            ZipEncryptionTests.ZipMember raw = ZipEncryptionTests.FindMember(archive, entry.RawName);
            ushort flags = ZipEncryptionTests.ReadUInt16(archive, raw.Local + 6);
            Assert.Equal(descriptors ? 9 : 1, flags & 9);
            Assert.Equal(20, ZipEncryptionTests.ReadUInt16(archive, raw.Local + 4));
            byte[] header = ZipEncryptionTests.DecryptZipCrypto(archive, raw.Payload, 12, Password);
            byte check = descriptors
                ? (byte)(ZipEncryptionTests.ReadUInt16(archive, raw.Central + 12) >> 8)
                : (byte)(ZipEncryptionTests.Crc32(expected) >> 24);
            Assert.Equal(check, header[11]);
            Assert.True(headers.Add(Convert.ToBase64String(header, 0, 11)), "Every member needs its own random header bytes.");
        }
        Assert.Equal(4, headers.Count);
    }

    [Fact]
    public void ContentStagedInATemporaryFileReadsBack() {
        // Above 8 MiB a member of unknown length is staged in a file, under a different key than the archive's.
        byte[] content = new byte[9 * 1024 * 1024 + 17];
        new Random(41).NextBytes(content);
        byte[] archive = ZipArchiveWriterTests.Write(new[] { ArchiveWriteEntry.File("large.bin", () => new MemoryStream(content)) },
            Options(ArchiveCompression.Stored, false));

        ArchiveMemberData entry = Assert.Single(ArchiveFormatReader.ReadZip(archive, new ArchiveMemberReadOptions { Password = Password }));
        Assert.True(content.AsSpan().SequenceEqual(entry.Data));
    }

    [Fact]
    public void AWrongPasswordIsAPasswordError() {
        byte[] archive = ZipArchiveWriterTests.Write(new[] { ArchiveWriteEntry.File("a.txt", new byte[5000]) },
            Options(ArchiveCompression.Deflate, false));
        // The check is one byte, so about one password in 256 passes it and has to fail on the content instead.
        for (int attempt = 0; attempt < 600; attempt++) {
            OfficePasswordException error = Assert.Throws<OfficePasswordException>(() =>
                ArchiveFormatReader.ReadZip(archive, new ArchiveMemberReadOptions { Password = "wrong" + attempt }));
            Assert.Equal(OfficePasswordFailureReason.Incorrect, error.Reason);
        }
    }

    [Theory]
    [InlineData(null, "requires a Password")]
    [InlineData("", "requires a Password")]
    [InlineData("zażółć", "ASCII")]
    public void PasswordsThatOtherProgramsWouldNotAcceptAreRefusedBeforeWriting(string? password, string reason) {
        using var output = new MemoryStream();
        ArgumentException error = Assert.Throws<ArgumentException>(() => ArchiveWriter.Create(output, ArchiveFormat.Zip,
            new ZipArchiveWriterOptions { Password = password, Encryption = ZipEncryptionMethod.WeakZipCrypto }));
        Assert.Contains(reason, error.Message);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void APasswordAloneKeepsUsingAes() {
        byte[] archive = ZipArchiveWriterTests.Write(new[] { ArchiveWriteEntry.File("a.txt", new byte[] { 1 }) },
            new ZipArchiveWriterOptions { Password = Password });
        Assert.Equal(99, ZipEncryptionTests.ReadUInt16(archive, ZipEncryptionTests.FindMember(archive, "a.txt").Central + 10));
    }

    [Fact]
    public void EditingKeepsTheEncryptionOfRetainedMembers() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "mixed.zip");
        byte[] kept = { 1, 2, 3, 4 }, added = { 5, 6, 7 };
        TestArchives.Write(ArchiveFormat.Zip, path, new[] { ArchiveWriteEntry.File("kept.bin", kept), ArchiveWriteEntry.File("old.bin", kept) },
            Options(ArchiveCompression.Deflate, true));
        byte[] before = File.ReadAllBytes(path);

        ArchiveEditor.Update(path, edits => {
            edits.Rename(1, "renamed.bin");
            edits.Add(ArchiveWriteEntry.File("aes.bin", added));
        }, new ZipArchiveWriterOptions { Password = Password });
        ArchiveEditor.Update(path, edits => edits.Add(ArchiveWriteEntry.File("zipcrypto.bin", added)), Options(ArchiveCompression.Stored, false));

        byte[] after = File.ReadAllBytes(path);
        Assert.Equal(Payload(before, "kept.bin"), Payload(after, "kept.bin"));
        Assert.Equal(Payload(before, "old.bin"), Payload(after, "renamed.bin"));
        Assert.Equal(99, ZipEncryptionTests.ReadUInt16(after, ZipEncryptionTests.FindMember(after, "aes.bin").Central + 10));
        Assert.Equal(0, ZipEncryptionTests.ReadUInt16(after, ZipEncryptionTests.FindMember(after, "zipcrypto.bin").Central + 10));
        var members = ArchiveFormatReader.ReadZip(after, new ArchiveMemberReadOptions { Password = Password })
            .ToDictionary(entry => entry.RelativePath, entry => entry.Data);
        Assert.Equal(kept, members["renamed.bin"]);
        Assert.Equal(added, members["aes.bin"]);
        Assert.Equal(added, members["zipcrypto.bin"]);
    }

    [Fact]
    public void AFolderCanBeEncryptedAndSplitIntoVolumes() {
        using var fixture = new ArchiveFixtures();
        string source = Directory.CreateDirectory(Path.Combine(fixture.Root, "source", "sub")).Parent!.FullName;
        byte[] content = new byte[150_000];
        new Random(7).NextBytes(content);
        File.WriteAllBytes(Path.Combine(source, "sub", "data.bin"), content);
        string path = Path.Combine(fixture.Root, "folder.zip");
        ZipArchiveWriterOptions options = Options(ArchiveCompression.Deflate, false);
        options.VolumeSize = ArchiveWriterOptions.MinimumVolumeSize;

        ArchiveWriter.CreateFromDirectory(source, path, options: options);

        string[] volumes = Directory.GetFiles(fixture.Root, "folder.z*").OrderBy(file => file.EndsWith(".zip", StringComparison.Ordinal))
            .ThenBy(file => file, StringComparer.Ordinal).ToArray();
        Assert.Equal(3, volumes.Length);
        string restored = Path.Combine(fixture.Root, "restored");
        ArchiveReader.Extract(volumes, restored, new ArchiveExtractionOptions { Password = Password });
        Assert.Equal(content, File.ReadAllBytes(Path.Combine(restored, "sub", "data.bin")));
    }

    private static byte[] Payload(byte[] archive, string name) {
        ZipEncryptionTests.ZipMember member = ZipEncryptionTests.FindMember(archive, name);
        return archive.Skip((int)member.Payload).Take((int)member.CompressedSize).ToArray();
    }

    private static ZipArchiveWriterOptions Options(ArchiveCompression compression, bool descriptors) => new() {
        Compression = compression, DataDescriptors = descriptors, Password = Password, Encryption = ZipEncryptionMethod.WeakZipCrypto
    };
}
