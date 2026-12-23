using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class RarLegacyEncryptionAndNamesTests {
    private const string Long60 = "abcdefghijklmnopqrstuvwxyz0123456789ABCDEFGHIJKLMNOPQRSTUVWX";
    private const string TextHash = "2c1984ce952c21bea78b1e915bd65aaa8de4c0f11339ef9a69162290e5e5965b";
    private const string SecondHash = "a8a1545d16a1c9d09791c39b04959c67a8ddc2977841b756c974e4091211af65";
    private const string NoiseHash = "2e7bea2591144932cb8c410c52f95079fbc4a1ea09b3b273047a2930f1227f92";
    private const string HelloHash = "f2a66ea1";

    [Theory]
    [InlineData("rar624/p-long60.rar", Long60)]
    [InlineData("rar624/p-solid.rar", "secret")]
    [InlineData("rar624/hp-solid-split.part01.rar", "secret")]
    // RAR 6.24 on macOS keyed this one with the low 16 bits of the last character.
    [InlineData("rar624/p-unicode.rar", "za\u017c\u00f3\u0142\u0107\uf600")]
    public void ReadsCompressedMembersEncryptedByRar(string first, string password) {
        string[] volumes = first.EndsWith(".part01.rar", StringComparison.Ordinal)
            ? Enumerable.Range(1, 4).Select(part => Fixture(first.Replace("part01", "part0" + part))).ToArray()
            : new[] { Fixture(first) };
        using var archive = ArchiveReader.Open(volumes, new ArchiveReaderOptions { Password = password });
        Assert.Equal(new[] { "noise.bin:" + NoiseHash, "second.txt:" + SecondHash, "text.txt:" + TextHash },
            archive.Entries.Select(entry => entry.Path + ":" + Hash(Read(archive, entry.Ordinal))).OrderBy(line => line, StringComparer.Ordinal));
        Assert.All(archive.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
    }

    [Theory]
    [InlineData("framing/enc-stored-v36.rar")]
    [InlineData("framing/enc-no-salt.rar")]
    public void ReadsEncryptedStoredMembers(string fixture) {
        using var archive = ArchiveReader.Open(Fixture(fixture), new ArchiveReaderOptions { Password = "secret" });
        Assert.StartsWith(HelloHash, Hash(Read(archive, Assert.Single(archive.Entries).Ordinal)));
    }

    [Fact]
    public void SeparatesAMissingPasswordFromAWrongOne() {
        using (var closed = ArchiveReader.Open(Fixture("rar624/p-solid.rar"))) {
            Assert.All(closed.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.PasswordRequired, member.Status));
            var required = Assert.Throws<OfficePasswordException>(() => Read(closed, 0));
            Assert.Equal(OfficePasswordFailureReason.Required, required.Reason);
            Assert.Equal("noise.bin", required.Item);
        }
        using (var wrong = ArchiveReader.Open(Fixture("framing/bad-wrong-key.rar"), new ArchiveReaderOptions { Password = "secret" })) {
            Assert.Equal(ArchiveVerificationStatus.PasswordRejected, Assert.Single(wrong.Verify().Members).Status);
            Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() => Read(wrong, 0)).Reason);
        }
        string encryptedHeaders = Fixture("rar624/cmt-hp.rar");
        Assert.Equal(OfficePasswordFailureReason.Required,
            Assert.Throws<OfficePasswordException>(() => ArchiveReader.Open(encryptedHeaders)).Reason);
        Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() =>
            ArchiveReader.Open(encryptedHeaders, new ArchiveReaderOptions { Password = "wrong" })).Reason);
    }

    [Fact]
    public void ChargesKeyDerivationToTheWorkLimit() {
        using var archive = ArchiveReader.Open(Fixture("framing/enc-stored-v36.rar"),
            new ArchiveReaderOptions { Password = "secret", MaxDecompressionWorkBytes = 1 << 20 });
        var error = Assert.Throws<OfficeLimitExceededException>(() => Read(archive, 0));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes), error.LimitName);
    }

    [Fact]
    public void ReportsOlderCiphersAsUnsupported() {
        byte[] bytes = File.ReadAllBytes(Fixture("framing/enc-stored-v36.rar"));
        // The file header follows the 7-byte marker and 13-byte main header. Its version is at offset 24.
        bytes[20 + 24] = 20;
        Reseal(bytes, 20);
        using var archive = ArchiveReader.Open(new MemoryStream(bytes), new ArchiveReaderOptions { Password = "secret" });
        Assert.Equal(ArchiveVerificationStatus.Unsupported, Assert.Single(archive.Verify().Members).Status);
        Assert.Throws<NotSupportedException>(() => Read(archive, 0));
    }

    [Fact]
    public void DecodesUnicodeNames() {
        using (var constructed = ArchiveReader.Open(Fixture("framing/names-unicode.rar")))
            Assert.Equal(new[] { "abc.txt", "пр.txt", "ł中😀", "żabc.txt", "рстуфхцчшщ", "АБВ", "āBC丁EFG", "dir/żć", "żółć-日本😀.txt" },
                constructed.Entries.Select(entry => entry.Path));
        // The compact form of the first name lost the high bits of the emoji.
        using var native = ArchiveReader.Open(Fixture("rar624/names.rar"));
        Assert.Equal(new[] { "żółć 日本 😀.txt", "пример.txt", "text.txt" }, native.Entries.Select(entry => entry.Path));
        Assert.All(native.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
    }

    [Fact]
    public void ReadsNamesInAnUnrecordedEncodingOnlyWithACodePage() {
        string archive = Fixture("framing/names-codepage-bytes.rar");
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(archive));
        using var opened = ArchiveReader.Open(archive, new ArchiveReaderOptions { ZipLegacyCodePage = 852 });
        Assert.Equal("żół.txt", Assert.Single(opened.Entries).Path);
    }

    [Fact]
    public void ChecksPathSafetyOnTheDecodedName() {
        byte[] bytes = File.ReadAllBytes(Fixture("rar624/names.rar"));
        // The second member's byte name is "пример.txt". Its first six bytes become "../../" in a header without the Unicode flag.
        int header = 20 + U16(bytes, 25) + (int)BitConverter.ToUInt32(bytes, 27);
        int nameSize = U16(bytes, header + 26);
        bytes[header + 4] &= 0xfd;
        for (int i = 0; i < nameSize; i++) bytes[header + 32 + i] = (byte)(i < 6 ? "../../"[i] : 'a');
        Reseal(bytes, header);
        using var fixtures = new ArchiveFixtures();
        Assert.ThrowsAny<IOException>(() => ArchiveReader.Extract(new MemoryStream(bytes), fixtures.Destination));
        Assert.False(Directory.Exists(fixtures.Destination));
    }

    [Theory]
    [InlineData("rar624/cmt-utf16.rar", "Zażółć 日本 comment")]
    [InlineData("rar624/cmt-hp.rar", "Plain ASCII comment.")]
    [InlineData("framing/old-comments.rar", "Archive comment text\r\nsecond line")]
    public void ReadsTheArchiveComment(string fixture, string comment) {
        using var archive = ArchiveReader.Open(Fixture(fixture), new ArchiveReaderOptions { Password = "secret" });
        Assert.Equal(comment, archive.Comment);
        Assert.Equal(ArchiveVerificationStatus.Verified, Assert.Single(archive.Verify().Members).Status);
    }

    [Theory]
    [InlineData("rar624/rr.rar", 1)]
    [InlineData("framing/services.rar", 2)]
    [InlineData("framing/old-blocks.rar", 1)]
    public void SkipsServiceRecords(string fixture, int members) {
        using var archive = ArchiveReader.Open(Fixture(fixture));
        Assert.Equal(members, archive.Entries.Count);
        Assert.All(archive.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
    }

    [Fact]
    public void FindsTheArchiveBehindAnExecutableModule() {
        byte[] marker = { 0x52, 0x61, 0x72, 0x21, 0x1a, 0x07, 0x00 };
        var module = new byte[70_000];
        module[0] = (byte)'M';
        module[1] = (byte)'Z';
        // A marker without a main header, and one whose main header has a wrong checksum.
        marker.CopyTo(module, 1000);
        marker.CopyTo(module, 65_530);
        new byte[] { 0, 0, 0x73, 0, 0, 13, 0 }.CopyTo(module, 65_537);

        byte[] single = module.Concat(File.ReadAllBytes(Fixture("rar624/link.rar"))).Concat(new byte[] { 1, 2, 3 }).ToArray();
        using (var archive = ArchiveReader.Open(new MemoryStream(single))) {
            Assert.Equal(ArchiveFormat.RarLegacy, archive.Format);
            Assert.Equal(TextHash, Hash(Read(archive, 0)));
        }

        using var fixtures = new ArchiveFixtures();
        string folder = Path.Combine(fixtures.Root, "volumes");
        Directory.CreateDirectory(folder);
        var volumes = new List<string> { Path.Combine(folder, "set.part01.exe") };
        File.WriteAllBytes(volumes[0], module.Concat(File.ReadAllBytes(Fixture("rar624/hp-solid-split.part01.rar"))).ToArray());
        for (int part = 2; part <= 4; part++) {
            volumes.Add(Path.Combine(folder, $"set.part0{part}.rar"));
            File.Copy(Fixture($"rar624/hp-solid-split.part0{part}.rar"), volumes[part - 1]);
        }
        ArchiveReader.Extract(volumes, fixtures.Destination, new ArchiveExtractionOptions { Password = "secret" });
        Assert.Equal(TextHash, Hash(File.ReadAllBytes(Path.Combine(fixtures.Destination, "text.txt"))));
    }

    [Fact]
    public void AppliesTheLinkPolicyToSymbolicLinks() {
        using (var archive = ArchiveReader.Open(Fixture("framing/symlinks.rar"), new ArchiveReaderOptions { Password = "secret" })) {
            ArchiveEntry[] links = archive.Entries.Where(entry => entry.Kind == ArchiveEntryKind.SymbolicLink).ToArray();
            Assert.Equal(new[] { "hello.txt", "../outside", "żó", "hello.txt" }, links.Select(link => link.LinkTarget));
            Assert.All(links, link => Assert.False(link.CanRead));
        }
        string native = Fixture("rar624/link.rar");
        using var refused = new ArchiveFixtures();
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Extract(native, refused.Destination));
        Assert.False(Directory.Exists(refused.Destination));
        using var escaping = new ArchiveFixtures();
        Assert.Throws<IOException>(() => ArchiveReader.Extract(Fixture("framing/symlinks.rar"), escaping.Destination,
            new ArchiveExtractionOptions { Password = "secret", Links = ArchiveExtractionLink.Create }));
        Assert.False(Directory.Exists(escaping.Destination));
#if NET6_0_OR_GREATER
        if (OperatingSystem.IsWindows()) return;
        using var created = new ArchiveFixtures();
        ArchiveReader.Extract(native, created.Destination, new ArchiveExtractionOptions { Links = ArchiveExtractionLink.Create });
        Assert.Equal("text.txt", new FileInfo(Path.Combine(created.Destination, "link")).LinkTarget);
#endif
    }

    private static byte[] Read(ArchiveReader archive, int ordinal) {
        using var output = new MemoryStream();
        archive.CopyTo(ordinal, output);
        return output.ToArray();
    }

    private static int U16(byte[] bytes, int offset) => bytes[offset] | bytes[offset + 1] << 8;

    /// <summary>Rewrites a block's checksum after a test changed the block.</summary>
    private static void Reseal(byte[] bytes, int block) {
        uint crc = uint.MaxValue;
        for (int i = block + 2; i < block + U16(bytes, block + 5); i++) {
            crc ^= bytes[i];
            for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? crc >> 1 ^ 0xedb88320 : crc >> 1;
        }
        bytes[block] = (byte)~crc;
        bytes[block + 1] = (byte)(~crc >> 8);
    }

    private static string Hash(byte[] bytes) {
        using var sha = SHA256.Create();
        return string.Concat(sha.ComputeHash(bytes).Select(value => value.ToString("x2")));
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", name);
}
