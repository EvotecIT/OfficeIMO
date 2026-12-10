using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;

namespace OfficeIMO.Archives.Tests;

public sealed class Iso9660Tests {
    private const int Sector = 2048;
    private static readonly DateTimeOffset FixedTime = new(2000, 1, 1, 0, 0, 0, TimeSpan.Zero);

    [Theory]
    [InlineData("bsdtar.iso")]
    [InlineData("hdiutil.iso")]
    [InlineData("hdiutil-udf.iso")]
    [InlineData("hdiutil-hybrid-boot.iso")]
    public void IndependentImagesExposeAuthoredNamesMetadataAndVerifiedPayloads(string fixtureName) {
        string path = Fixture(fixtureName);
        using var manifest = JsonDocument.Parse(File.ReadAllText(Fixture("manifest.json")));
        var fixture = manifest.RootElement.GetProperty(fixtureName);
        Assert.Equal(fixture.GetProperty("sha256").GetString(), Hash(File.ReadAllBytes(path)));

        using var input = File.OpenRead(path);
        input.Position = 5;
        Assert.Equal(ArchiveFormat.Iso9660, ArchiveReader.Detect(input));
        using var archive = ArchiveReader.Open(input);
        Assert.Equal(5, input.Position);
        Assert.Equal(ArchiveFormat.Iso9660, archive.Format);
        var members = fixture.GetProperty("members").EnumerateObject().ToDictionary(member => member.Name, member => member.Value);
        Assert.Equal(members.Keys.OrderBy(name => name, StringComparer.Ordinal),
            archive.Entries.Select(entry => entry.RawName).OrderBy(name => name, StringComparer.Ordinal));

        var files = new List<int>();
        foreach (ArchiveEntry entry in archive.Entries) {
            JsonElement expected = members[entry.RawName];
            Assert.Equal(expected.GetProperty("kind").GetString(), entry.Kind.ToString());
            if (expected.TryGetProperty("target", out var target)) Assert.Equal(target.GetString(), entry.LinkTarget);
            // El Torito boot images have no directory record and so no time.
            if (!entry.RawName.StartsWith("[BOOT]/", StringComparison.Ordinal)) Assert.Equal(FixedTime, entry.LastWriteTime);
            if (entry.Kind == ArchiveEntryKind.File && fixtureName.StartsWith("hdiutil-", StringComparison.Ordinal)
                && !entry.RawName.StartsWith("[BOOT]/", StringComparison.Ordinal)) {
                Assert.Equal(0x1A4, entry.UnixMode);
                // Rock Ridge records a creation time and these UDF file entries do not, so this shows the hybrid image was read through UDF.
                Assert.Null(entry.CreationTime);
            }
            if (entry.Kind == ArchiveEntryKind.File) {
                using var output = new MemoryStream();
                archive.CopyTo(entry.Ordinal, output);
                Assert.Equal(expected.GetProperty("sha256").GetString(), Hash(output.ToArray()));
                files.Add(entry.Ordinal);
            }
        }
        var plan = archive.PlanRead(files);
        Assert.Equal(plan.SelectedBytes, plan.DecodedBytes);
        Assert.All(archive.Verify(files).Members, member => {
            Assert.Equal(ArchiveIntegrityChecks.Structure, member.IntegrityChecks);
            Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
        });

        if (fixtureName == "bsdtar.iso") {
            var executable = Assert.Single(archive.Entries, entry => entry.RawName == "copy-of-runner.sh");
            Assert.Equal(0x49, executable.UnixMode & 0x49);
            Assert.Equal(2u, executable.UnixLinkCount);
            Assert.Equal(0ul, executable.Owner!.UserId);
            Assert.Equal(0ul, executable.Owner.GroupId);
            var device = Assert.Single(archive.Entries, entry => entry.RawName == "fixture-device");
            Assert.NotNull(device.UnixDeviceNumber);
            Assert.False(device.CanRead);
            foreach (string special in new[] { "symlink", "runner.sh", "fixture-device" }) {
                using var blocked = new ArchiveFixtures();
                Assert.Throws<NotSupportedException>(() => ArchiveReader.Extract(path, blocked.Destination, new() {
                    IncludeFile = name => name == special
                }));
                Assert.False(Directory.Exists(blocked.Destination));
            }
        }

        bool udf = fixtureName != "bsdtar.iso" && fixtureName != "hdiutil.iso";
        string selected = fixtureName == "bsdtar.iso" ? "a/b/c/d/e/f/g/h/i/leaf.txt" : udf ? "docs/deep/note.txt" : "Notes Archive/Résumé.txt";
        using var staging = new ArchiveFixtures();
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Extract(path, staging.Destination,
            new() { AllowedFormats = new[] { ArchiveFormat.Cpio } }));
        var result = ArchiveReader.Extract(path, staging.Destination, new() {
            AllowedFormats = new[] { ArchiveFormat.Iso9660 },
            IncludeFile = name => name == selected
        });
        Assert.Equal(selected, Assert.Single(result.Files).RelativePath);
        Assert.Equal(members[selected].GetProperty("sha256").GetString(), Hash(File.ReadAllBytes(Path.Combine(staging.Destination, selected))));

        var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();
        Assert.Contains(reader.Enumerate(input, fixtureName, new() { ComputeHashes = false }), chunk =>
            chunk.Location.Path == fixtureName + "::" + selected && chunk.Text.Contains(fixtureName == "bsdtar.iso" ? "Relocated directory" : udf ? "nested" : "Apple Joliet"));
    }

    [Theory]
    [InlineData("endian", "byte orders")]
    [InlineData("overlap", "non-overlapping")]
    [InlineData("extent", "in-bounds file section")]
    [InlineData("continuation", "continuation loop")]
    [InlineData("directory", "child directory")]
    public void MalformedStructuresFailBeforeStagingPublication(string defect, string expected) {
        byte[] image = File.ReadAllBytes(Fixture("bsdtar.iso"));
        int root = checked((int)Little32(image, 16 * Sector + 158)) * Sector;
        int target;
        switch (defect) {
            case "endian":
                target = 16 * Sector + 80;
                image[target + 4] ^= 0x10;
                break;
            case "overlap":
            case "extent":
                target = FindRecord(image, root, "COPY_OF_.SH;1", fallback: record =>
                    image[record + 25] == 0 && Little32(image, record + 10) > 0) + 2;
                Both32(image, target, defect == "overlap" ? (uint)(root / Sector) : uint.MaxValue);
                break;
            case "continuation":
                target = FindSystemUse(image, root, "CE");
                int continuation = checked((int)Little32(image, target + 4)) * Sector + checked((int)Little32(image, target + 12));
                Array.Copy(image, target, image, continuation, 28);
                Array.Clear(image, continuation + 28, (int)Little32(image, target + 20) - 28);
                target = continuation;
                break;
            default:
                target = FindRecord(image, root, "A") + 2;
                Both32(image, target, (uint)(root / Sector));
                break;
        }
        using var output = new ArchiveFixtures();
        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveReader.Extract(new MemoryStream(image), output.Destination));
        Assert.False(Directory.Exists(output.Destination));
        Assert.Equal("ISO 9660", error.Format);
        Assert.Contains(expected, error.Expected);
        Assert.True(error.Offset >= target - 2 && error.Offset <= target + 4);
    }

    [Fact]
    public void DirectoryAndPayloadAdmissionUseExistingArchiveLimits() {
        string source = Fixture("bsdtar.iso");
        foreach (var (options, limit) in new (ArchiveReaderOptions, string)[] {
            (new() { MaxEntryCount = 3 }, nameof(ArchiveReaderOptions.MaxEntryCount)),
            (new() { MaxPathDepth = 8 }, nameof(ArchiveReaderOptions.MaxPathDepth)),
            (new() { MaxMetadataBytes = 8192 }, nameof(ArchiveReaderOptions.MaxMetadataBytes)),
            (new() { MaxExpandedBytes = 1 }, nameof(ArchiveReaderOptions.MaxExpandedBytes))
        }) {
            var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveReader.Open(source, options));
            Assert.Equal(limit, error.LimitName);
        }
    }

    [Fact]
    public void VerifiedBatchAndExtractionJoinNonadjacentFileSections() {
        byte[] first = Enumerable.Repeat((byte)0xCA, Sector).ToArray();
        byte[] last = { 12, 34, 56 };
        byte[] image = Write(new[] {
            ArchiveWriteEntry.File("A.BIN", first),
            ArchiveWriteEntry.File("B.BIN", new byte[Sector]),
            ArchiveWriteEntry.File("C.BIN", last)
        }, new() { Joliet = false, RockRidge = false });
        int root = checked((int)Little32(image, 16 * Sector + 158)) * Sector;
        int a = FindRecord(image, root, "A.BIN;1");
        int b = FindRecord(image, root, "B.BIN;1");
        int c = FindRecord(image, root, "C.BIN;1");
        byte[] record = image.Skip(b).Take(image[b]).ToArray();
        Assert.Equal(record.Length, image[c]);
        image[a + 25] |= 128;
        Array.Copy(image, c, image, b, record.Length);
        image[b + 33] = (byte)'A';
        record.CopyTo(image, c);

        using var archive = ArchiveReader.Open(new MemoryStream(image));
        var member = Assert.Single(archive.Entries, entry => entry.RawName == "A.BIN");
        Assert.Equal(first.Length + last.Length, member.Length);
        byte[] expected = first.Concat(last).ToArray();
        using var batch = archive.ReadMembers(new[] { member.Ordinal }, expected.Length);
        using var content = new MemoryStream();
        Assert.Single(batch.Members).Content.CopyTo(content);
        Assert.Equal(expected, content.ToArray());
        using var output = new ArchiveFixtures();
        ArchiveReader.Extract(new MemoryStream(image), output.Destination, new() { IncludeFile = name => name == "A.BIN" });
        Assert.Equal(expected, File.ReadAllBytes(Path.Combine(output.Destination, "A.BIN")));
    }

    [Fact]
    public void FilesShareSectionsAndRepeatSectionsWithoutRockRidge() {
        byte[] shared = { 1, 2, 3 };
        byte[] image = Write(new[] {
            ArchiveWriteEntry.File("A.BIN", shared),
            ArchiveWriteEntry.File("B.BIN", new byte[] { 9 }),
            ArchiveWriteEntry.File("C.BIN", new byte[] { 7, 7 })
        }, new() { Joliet = false, RockRidge = false });
        int root = checked((int)Little32(image, 16 * Sector + 158)) * Sector;
        int a = FindRecord(image, root, "A.BIN;1");
        int b = FindRecord(image, root, "B.BIN;1");
        int c = FindRecord(image, root, "C.BIN;1");
        // A lists its section twice; C is a separate file whose single section is A's section.
        image[a + 25] |= 128;
        image[b + 33] = (byte)'A';
        foreach (int record in new[] { b, c }) {
            Both32(image, record + 2, Little32(image, a + 2));
            Both32(image, record + 10, Little32(image, a + 10));
        }

        using var output = new ArchiveFixtures();
        ArchiveReader.Extract(new MemoryStream(image), output.Destination);
        Assert.Equal(shared.Concat(shared).ToArray(), File.ReadAllBytes(Path.Combine(output.Destination, "A.BIN")));
        Assert.Equal(shared, File.ReadAllBytes(Path.Combine(output.Destination, "C.BIN")));
    }

    [Fact]
    public void JolietNamesAcceptUtf16SurrogatePairsButNotLoneSurrogates() {
        // Windows mastering tools write emoji and CJK Extension B characters as UTF-16 surrogate pairs.
        byte[] pair = Encoding.BigEndianUnicode.GetBytes("\U0001F600\U00020BB7.txt");
        Assert.Equal("\U0001F600\U00020BB7.txt", Iso9660Wire.Name(pair, joliet: true, 0));

        byte[] lone = { 0xD8, 0x3D, 0x00, (byte)'a' };
        Assert.Throws<ArchiveCorruptionException>(() => Iso9660Wire.Name(lone, joliet: true, 0));
        Assert.Throws<ArchiveCorruptionException>(() => Iso9660Wire.Name(new byte[] { 0x00, (byte)'a', 0xDE, 0x00 }, joliet: true, 0));
    }

    [Fact]
    public void TruncatedJolietNamesDoNotEndInASpace() {
        string name = new string('a', 63) + " z";
        byte[] image = Write(new[] { ArchiveWriteEntry.File(name, new byte[] { 1 }) }, new() { RockRidge = false });

        using var output = new ArchiveFixtures();
        var result = ArchiveReader.Extract(new MemoryStream(image), output.Destination);
        Assert.Equal(new string('a', 63), Assert.Single(result.Files).RelativePath);
    }

    [Fact]
    public void TruncatedPrimaryNamesAvoidWindowsDeviceNames() {
        byte[] image = Write(new[] { ArchiveWriteEntry.File("CONSOLE.abcdefghijklmnopqrstuvwxyza", new byte[] { 1 }) },
            new() { Level = Iso9660InterchangeLevel.Level2, RockRidge = false, Joliet = false });

        using var output = new ArchiveFixtures();
        var result = ArchiveReader.Extract(new MemoryStream(image), output.Destination);
        string name = Assert.Single(result.Files).RelativePath;
        Assert.NotEqual("CON", name.Substring(0, name.IndexOf('.')), StringComparer.OrdinalIgnoreCase);
    }

    [Fact]
    public void JolietAliasesStayDistinctWhenTheyDifferOnlyByCase() {
        byte[] image = Write(new[] {
            ArchiveWriteEntry.File("a;b.txt", new byte[] { 1 }),
            ArchiveWriteEntry.File("A_b.txt", new byte[] { 2 })
        }, new() { RockRidge = false });

        using var output = new ArchiveFixtures();
        var result = ArchiveReader.Extract(new MemoryStream(image), output.Destination);
        Assert.Equal(2, result.Files.Select(file => file.RelativePath).Distinct(StringComparer.OrdinalIgnoreCase).Count());
        Assert.Equal(new byte[] { 1, 2 }, result.Files
            .SelectMany(file => File.ReadAllBytes(Path.Combine(output.Destination, file.RelativePath))).OrderBy(value => value));
    }

    [Fact]
    public void AssociatedFileSharesAnIdentifierWithoutClaimingTheOutputPath() {
        byte[] image = Write(new[] {
            ArchiveWriteEntry.File("A.BIN", new byte[] { 1 }),
            ArchiveWriteEntry.File("B.BIN", new byte[] { 2 })
        }, new() { Joliet = false, RockRidge = false });
        int root = checked((int)Little32(image, 16 * Sector + 158)) * Sector;
        int a = FindRecord(image, root, "A.BIN;1");
        int b = FindRecord(image, root, "B.BIN;1");
        image[a + 25] |= 4;
        image[b + 33] = (byte)'A';

        using var archive = ArchiveReader.Open(new MemoryStream(image));
        var associated = Assert.Single(archive.Entries, entry => entry.IsAssociatedFile);
        Assert.Equal("A.BIN", associated.RawName);
        using var content = archive.OpenRead(associated.Ordinal);
        Assert.Equal(1, content.ReadByte());
        Assert.Equal(new string?[] { null, "A.BIN" }, archive.GetPortablePaths());

        using var output = new ArchiveFixtures();
        ArchiveReader.Extract(new MemoryStream(image), output.Destination, new() { IncludeFile = path => path == "A.BIN" });
        Assert.Equal(new byte[] { 2 }, File.ReadAllBytes(Path.Combine(output.Destination, "A.BIN")));
    }

    [Fact]
    public void WriterProducesPinnedBytesAcrossEntryOrderWithBothFilenameExtensions() {
        var settings = new Iso9660ArchiveWriterOptions { Timestamp = FixedTime };
        var entries = WriterEntries();
        byte[] bytes = Write(entries, settings);
        Assert.Equal("98c7f68961ab9c30be3684f2a5cf136e226f04b2b47d870b6083b37a364443f9", Hash(bytes));
        using var output = new MemoryStream();
        using (var writer = new Iso9660ArchiveWriter(output, settings, leaveOpen: true))
            foreach (ArchiveWriteEntry entry in Enumerable.Reverse(entries)) writer.Add(entry);
        Assert.Equal(bytes, output.ToArray());

        using var archive = ArchiveReader.Open(new MemoryStream(bytes));
        Assert.Equal(entries.Where(entry => !entry.IsDirectory).Select(entry => entry.Path).OrderBy(name => name, StringComparer.Ordinal),
            archive.Entries.Where(entry => entry.Kind == ArchiveEntryKind.File).Select(entry => entry.RawName).OrderBy(name => name, StringComparer.Ordinal));
        var main = Assert.Single(archive.Entries, entry => entry.RawName == "docs/Résumé.txt");
        Assert.Equal(0x49, main.UnixMode & 0x49);
        Assert.Equal(FixedTime, main.LastWriteTime);
        using var payload = new StreamReader(archive.OpenRead(main.Ordinal));
        Assert.Equal("ISO interop\n", payload.ReadToEnd());

        using var plain = ArchiveReader.Open(new MemoryStream(Write(new[] {
            ArchiveWriteEntry.File("longfilename.txt", new byte[1])
        }, new() { Level = Iso9660InterchangeLevel.Level2, Joliet = false, RockRidge = false })));
        Assert.Equal("LONGFILENAME.TXT", Assert.Single(plain.Entries).RawName);
    }

    [Fact]
    public void WritersRejectFourGiBBeforeReadingOrPublishing() {
        using var output = new MemoryStream();
        using var input = new FourGiBStream();
        using var buffered = new Iso9660ArchiveWriter(output, leaveOpen: true);
        Assert.Contains("4 GiB", Assert.Throws<NotSupportedException>(() => buffered.AddFile("huge.bin", input)).Message);
        Assert.Contains("4 GiB", Assert.Throws<NotSupportedException>(() => TestArchives.Write(ArchiveFormat.Iso9660, output,
            new[] { ArchiveWriteEntry.File("huge.bin", () => new FourGiBStream()) })).Message);
        Assert.Equal(0, output.Length);
    }

    private sealed class FourGiBStream : MemoryStream {
        public override long Length => 1L << 32;
        public override int Read(byte[] buffer, int offset, int count) =>
            throw new InvalidOperationException("The oversized source must be rejected before reading it.");
    }

    internal static ArchiveWriteEntry[] WriterEntries() => new[] {
        ArchiveWriteEntry.Directory("empty"),
        ArchiveWriteEntry.File("docs/Résumé.txt", Encoding.UTF8.GetBytes("ISO interop\n"), unixExecuteBits: 0x49),
        ArchiveWriteEntry.File("docs/resume-long.txt", Array.Empty<byte>()),
        ArchiveWriteEntry.File("docs/resume-longer.txt", Encoding.UTF8.GetBytes("level-one collision\n")),
        ArchiveWriteEntry.File("docs/" + new string('n', 248) + "é.txt", Encoding.UTF8.GetBytes("extended name\n"))
    };

    private static byte[] Write(IEnumerable<ArchiveWriteEntry> entries, Iso9660ArchiveWriterOptions options) {
        using var output = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Iso9660, output, entries, options);
        return output.ToArray();
    }

    private static int FindRecord(byte[] image, int root, string identifier, Func<int, bool>? fallback = null) {
        for (int position = root; image[position] != 0; position += image[position])
            if (Encoding.ASCII.GetString(image, position + 33, image[position + 32]) == identifier || fallback?.Invoke(position) == true)
                return position;
        throw new InvalidOperationException("The test image lacks directory record " + identifier);
    }

    private static int FindSystemUse(byte[] image, int record, string tag) {
        int nameLength = image[record + 32];
        for (int position = record + 33 + nameLength + 1 - nameLength % 2;
             position + 4 <= record + image[record] && image[position + 2] >= 4; position += image[position + 2])
            if (Encoding.ASCII.GetString(image, position, 2) == tag) return position;
        throw new InvalidOperationException("The test image lacks SUSP field " + tag);
    }

    private static uint Little32(byte[] image, int offset) => BinaryPrimitives.ReadUInt32LittleEndian(image.AsSpan(offset));
    private static void Both32(byte[] image, int offset, uint value) {
        BinaryPrimitives.WriteUInt32LittleEndian(image.AsSpan(offset), value);
        BinaryPrimitives.WriteUInt32BigEndian(image.AsSpan(offset + 4), value);
    }
    [Fact]
    public void HybridImageWithAnUnsupportedUdfPartitionFallsBackToItsIsoTree() {
        byte[] image = File.ReadAllBytes(Fixture("hdiutil-hybrid-boot.iso"));
        int logical = FindUdfDescriptor(image, 6);
        // Declare one sparable partition map, which this reader leaves to the ISO 9660 tree.
        BinaryPrimitives.WriteUInt32LittleEndian(image.AsSpan(logical + 264), 64);
        BinaryPrimitives.WriteUInt32LittleEndian(image.AsSpan(logical + 268), 1);
        image[logical + 440] = 2;
        image[logical + 441] = 64;
        "*UDF Sparable Partition"u8.CopyTo(image.AsSpan(logical + 445));
        SealUdfTag(image, logical, 440 + 64 - 16);

        using var archive = ArchiveReader.Open(new MemoryStream(image));

        ArchiveEntry note = Assert.Single(archive.Entries, entry => entry.RawName == "docs/deep/note.txt");
        Assert.NotNull(note.CreationTime);
        Assert.Equal("docs/deep/note.txt", Assert.Single(archive.Entries, entry => entry.RawName == "link-to-note").LinkTarget);
        Assert.Contains(archive.Entries, entry => entry.RawName == "[BOOT]/1-BIOS-NoEmulation.img");
    }

    [Fact]
    public void UdfImageWithADamagedFileIdentifierIsRejected() {
        byte[] image = File.ReadAllBytes(Fixture("hdiutil-udf.iso"));
        int sector = FindUdfDescriptor(image, 257);
        image[sector + 4] ^= 0xFF;

        Assert.Throws<ArchiveCorruptionException>(() => ArchiveReader.Open(new MemoryStream(image)));
    }

    private static int FindUdfDescriptor(byte[] image, ushort tag) {
        for (int offset = 19 * Sector; offset < image.Length; offset += Sector) {
            if (BinaryPrimitives.ReadUInt16LittleEndian(image.AsSpan(offset)) == tag
                && BinaryPrimitives.ReadUInt16LittleEndian(image.AsSpan(offset + 2)) is 2 or 3) return offset;
        }
        throw new InvalidOperationException("The fixture has no UDF descriptor " + tag + ".");
    }

    /// <summary>Recomputes a UDF descriptor tag's CRC (CRC-ITU-T) and checksum after an edit.</summary>
    private static void SealUdfTag(byte[] image, int offset, int crcLength) {
        ushort crc = 0;
        for (int i = 0; i < crcLength; i++) {
            crc ^= (ushort)(image[offset + 16 + i] << 8);
            for (int bit = 0; bit < 8; bit++) crc = (ushort)((crc & 0x8000) != 0 ? (crc << 1) ^ 0x1021 : crc << 1);
        }
        BinaryPrimitives.WriteUInt16LittleEndian(image.AsSpan(offset + 8), crc);
        BinaryPrimitives.WriteUInt16LittleEndian(image.AsSpan(offset + 10), (ushort)crcLength);
        byte sum = 0;
        for (int i = 0; i < 16; i++) if (i != 4) sum = unchecked((byte)(sum + image[offset + i]));
        image[offset + 4] = sum;
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "Iso9660", name);

    private static string Hash(byte[] bytes) {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", string.Empty).ToLowerInvariant();
    }
}
