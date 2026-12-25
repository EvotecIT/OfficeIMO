namespace OfficeIMO.Archives.Tests;

public sealed class ZipEncryptionTests {
    private const string Password = "correct horse";
    private static readonly string[] Members = { "text.txt", "mixed.bin", "tiny.txt", "empty.bin" };

    [Theory]
    [InlineData("zipcrypto-infozip.zip")]
    [InlineData("zipcrypto-infozip-stored.zip")]
    [InlineData("zipcrypto-7zip.zip")]
    [InlineData("aes128-7zip.zip")]
    [InlineData("aes192-7zip.zip")]
    [InlineData("aes256-7zip.zip")]
    [InlineData("aes256-7zip-stored.zip")]
    public void ReadsEveryMemberWrittenByTheReferenceTools(string fixture) {
        IReadOnlyList<ArchiveMemberData> entries = ArchiveFormatReader.ReadZip(ReadFixture(fixture), new ArchiveMemberReadOptions { Password = Password });
        Assert.Equal(Members.OrderBy(name => name, StringComparer.Ordinal), entries.Select(entry => entry.RelativePath).OrderBy(name => name, StringComparer.Ordinal));
        foreach (ArchiveMemberData entry in entries) Assert.Equal(ReadInput(entry.RelativePath), entry.Data);
    }

    [Fact]
    public void ZipCryptoWithADataDescriptorChecksTheTimeByte() {
        // Info-ZIP reading standard input writes a descriptor and puts the time's high byte in the encryption header.
        ArchiveMemberData entry = Assert.Single(ArchiveFormatReader.ReadZip(ReadFixture("zipcrypto-infozip-descriptor.zip"),
            new ArchiveMemberReadOptions { Password = Password }));
        Assert.Equal(ReadInput("text.txt"), entry.Data);
    }

    [Theory]
    [InlineData("zipcrypto-infozip.zip")]
    [InlineData("aes256-7zip.zip")]
    public void MissingAndWrongPasswordsRaiseThePasswordError(string fixture) {
        OfficePasswordException missing = Assert.Throws<OfficePasswordException>(() => ArchiveFormatReader.ReadZip(ReadFixture(fixture)));
        Assert.Equal(OfficePasswordFailureReason.Required, missing.Reason);

        OfficePasswordException wrong = Assert.Throws<OfficePasswordException>(() =>
            ArchiveFormatReader.ReadZip(ReadFixture(fixture), new ArchiveMemberReadOptions { Password = "battery staple" }));
        Assert.Equal(OfficePasswordFailureReason.Incorrect, wrong.Reason);
    }

    [Fact]
    public void InspectionListsEncryptedMembersAndOpensThemOnlyWithThePassword() {
        using (ArchiveReader locked = ArchiveReader.Open(new MemoryStream(ReadFixture("aes128-7zip.zip")))) {
            ArchiveEntry text = locked.Entries.Single(entry => entry.RawName == "text.txt");
            Assert.Equal("ZIP_PASSWORD", text.Diagnostic?.Code);
            Assert.Equal(ArchiveCompression.Deflate, text.Compression);
            Assert.Throws<OfficePasswordException>(() => locked.OpenRead(text.Ordinal));
            Assert.Throws<OfficePasswordException>(() => locked.ReadMembers(new[] { text.Ordinal }, long.MaxValue));
            var destination = new MemoryStream();
            OfficePasswordException copyError = Assert.Throws<OfficePasswordException>(() => locked.CopyTo(text.Ordinal, destination));
            Assert.Equal(OfficePasswordFailureReason.Required, copyError.Reason);
            Assert.Equal(0, destination.Length);
        }

        using ArchiveReader open = ArchiveReader.Open(new MemoryStream(ReadFixture("aes128-7zip.zip")),
            new ArchiveReaderOptions { Password = Password });
        Assert.All(open.Entries, entry => Assert.Null(entry.Diagnostic));
        Assert.All(open.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        ArchiveEntry mixed = open.Entries.Single(entry => entry.RawName == "mixed.bin");
        using Stream content = open.OpenRead(mixed.Ordinal);
        var copy = new MemoryStream();
        content.CopyTo(copy);
        Assert.Equal(ReadInput("mixed.bin"), copy.ToArray());
    }

    [Fact]
    public void ExtractionDecryptsToTheDestination() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-zip-encryption-" + Guid.NewGuid().ToString("N"));
        try {
            string package = Path.Combine(root, "package.zip");
            Directory.CreateDirectory(root);
            File.WriteAllBytes(package, ReadFixture("zipcrypto-7zip.zip"));
            ArchiveReader.Extract(package, Path.Combine(root, "out"), new ArchiveExtractionOptions { Password = Password });
            foreach (string member in Members) Assert.Equal(ReadInput(member), File.ReadAllBytes(Path.Combine(root, "out", member)));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void ChangedAesCiphertextFailsAuthenticationAtTheCode() {
        byte[] archive = ReadFixture("aes256-7zip.zip");
        ZipMember member = FindMember(archive, "mixed.bin");
        archive[member.Payload + 16 + 2 + 100] ^= 0x01;
        OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() =>
            ArchiveFormatReader.ReadZip(archive, new ArchiveMemberReadOptions { Password = Password }));
        Assert.Equal(member.Payload + member.CompressedSize - 10, error.Offset);
    }

    [Fact]
    public void LocalAndCentralAesFieldsMustAgree() {
        byte[] archive = ReadFixture("aes256-7zip.zip");
        ZipMember member = FindMember(archive, "text.txt");
        // Only the local header claims AE-1, which would otherwise decide nothing.
        SetAesVersion(archive, member.Local + 30 + member.NameLength, ReadUInt16(archive, member.Local + 28), 1);

        Assert.Throws<OfficeInvalidFileException>(() => ArchiveFormatReader.ReadZip(archive, new ArchiveMemberReadOptions { Password = Password }));
    }

    [Fact]
    public void AeVersionTwoMembersMustStoreAZeroCrc() {
        byte[] archive = ReadFixture("aes256-7zip.zip");
        ZipMember member = FindMember(archive, "text.txt");
        uint crc = Crc32(ReadInput("text.txt"));
        WriteUInt32(archive, member.Central + 16, crc);
        WriteUInt32(archive, member.Local + 14, crc);

        Assert.Throws<OfficeInvalidFileException>(() => ArchiveFormatReader.ReadZip(archive, new ArchiveMemberReadOptions { Password = Password }));
    }

    [Fact]
    public void AeVersionOneMembersAlsoCheckTheCrc() {
        // 7-Zip writes AE-2 only. AE-1 differs in the extra field's version and in storing the real CRC.
        byte[] archive = ReadFixture("aes256-7zip.zip");
        ZipMember member = FindMember(archive, "text.txt");
        uint crc = Crc32(ReadInput("text.txt"));
        SetAesVersion(archive, member.Local + 30 + member.NameLength, ReadUInt16(archive, member.Local + 28), 1);
        SetAesVersion(archive, member.Central + 46 + member.NameLength, ReadUInt16(archive, member.Central + 30), 1);
        WriteUInt32(archive, member.Local + 14, crc);
        WriteUInt32(archive, member.Central + 16, crc);
        var options = new ArchiveMemberReadOptions { Password = Password };
        Assert.Equal(ReadInput("text.txt"), ArchiveFormatReader.ReadZip(archive, options).Single(entry => entry.RelativePath == "text.txt").Data);

        WriteUInt32(archive, member.Local + 14, crc ^ 1);
        WriteUInt32(archive, member.Central + 16, crc ^ 1);
        OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() => ArchiveFormatReader.ReadZip(archive, options));
        Assert.Contains("checksum", error.Message);
    }

    [Fact]
    public void AMemberWithoutItsAesFieldIsReportedAsDamaged() {
        using var output = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Zip, output, new[] { ArchiveWriteEntry.File("text.txt", new byte[] { 1 }) },
            new ZipArchiveWriterOptions { Password = Password });
        byte[] archive = output.ToArray();
        ZipMember member = FindMember(archive, "text.txt");
        int extra = member.Central + 46 + "text.txt".Length;
        Assert.Equal(0x9901, ReadUInt16(archive, extra));
        archive[extra] = 0x02;
        using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(archive), new ArchiveReaderOptions { Password = Password });
        Assert.Equal(OfficeDiagnosticSeverity.Error, Assert.Single(reader.Entries).Diagnostic?.Severity);
    }

    [Fact]
    public void StrongEncryptionIsReportedAsUnsupported() {
        byte[] archive = ReadFixture("zipcrypto-7zip.zip");
        ZipMember member = FindMember(archive, "text.txt");
        archive[member.Central + 8] |= 0x40;
        archive[member.Local + 6] |= 0x40;
        using ArchiveReader inspection = ArchiveReader.Open(new MemoryStream(archive), new ArchiveReaderOptions { Password = Password });
        Assert.Equal("ZIP_ENCRYPTION", inspection.Entries.Single(entry => entry.RawName == "text.txt").Diagnostic?.Code);
        Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ReadZip(archive, new ArchiveMemberReadOptions { Password = Password }));
    }

    [Theory]
    [InlineData("zipcrypto-7zip.zip")]
    [InlineData("zipcrypto-infozip.zip")]
    [InlineData("aes128-7zip.zip")]
    public void FlippedBitsFailWithTypedErrorsOnly(string fixture) {
        byte[] original = ReadFixture(fixture);
        var random = new Random(5);
        var options = new ArchiveMemberReadOptions { Password = Password };
        for (int trial = 0; trial < 300; trial++) {
            byte[] damaged = (byte[])original.Clone();
            int position = random.Next(damaged.Length);
            damaged[position] ^= (byte)(1 << random.Next(8));
            IReadOnlyList<ArchiveMemberData>? entries = null;
            Exception? error = Record.Exception(() => entries = ArchiveFormatReader.ReadZip(damaged, options));
            if (error == null) {
                // Bits no reader checks (timestamps, attributes, comments) leave the decoded members unchanged.
                foreach (ArchiveMemberData entry in entries!) Assert.Equal(ReadInput(entry.RelativePath), entry.Data);
                continue;
            }
            Assert.True(error is OfficePasswordException or OfficeInvalidFileException or InvalidDataException
                    or NotSupportedException or OfficeLimitExceededException,
                $"Flipping a bit at byte {position} raised {error.GetType().Name}: {error.Message}");
        }
    }

    internal readonly struct ZipMember {
        internal ZipMember(int central, int local, int nameLength, long payload, long compressedSize) {
            Central = central; Local = local; NameLength = nameLength; Payload = payload; CompressedSize = compressedSize;
        }
        internal int Central { get; }
        internal int Local { get; }
        internal int NameLength { get; }
        internal long Payload { get; }
        internal long CompressedSize { get; }
    }

    [Fact]
    public void DeflateStoredBlocksLargerThanTheValidatorBufferDecrypt() {
        // The Deflate validator skips stored blocks it has not buffered, so the decrypting stream must move forward
        // through the skipped bytes. Three stored blocks of 65,535, 65,535 and 1 bytes cross its 80 KiB buffer.
        var random = new Random(3847);
        byte[] content = new byte[65535 * 2 + 1];
        random.NextBytes(content);
        byte[] archive = ZipCryptoArchive("blocks.bin", content, StoredDeflate(content, 65535, 65535, 1));

        ArchiveMemberData entry = Assert.Single(ArchiveFormatReader.ReadZip(archive, new ArchiveMemberReadOptions { Password = Password }));

        Assert.Equal(content, entry.Data);
    }

    internal static ZipMember FindMember(byte[] archive, string name) {
        int end = archive.Length - 22;
        while (ReadUInt32(archive, end) != 0x06054b50) end--;
        int cursor = (int)ReadUInt32(archive, end + 16);
        for (int index = 0; index < ReadUInt16(archive, end + 10); index++) {
            int nameLength = ReadUInt16(archive, cursor + 28);
            if (Encoding.UTF8.GetString(archive, cursor + 46, nameLength) == name) {
                int local = (int)ReadUInt32(archive, cursor + 42);
                long payload = local + 30L + ReadUInt16(archive, local + 26) + ReadUInt16(archive, local + 28);
                return new ZipMember(cursor, local, nameLength, payload, ReadUInt32(archive, cursor + 20));
            }
            cursor += 46 + nameLength + ReadUInt16(archive, cursor + 30) + ReadUInt16(archive, cursor + 32);
        }
        throw new InvalidOperationException("Member not found: " + name);
    }

    private static void SetAesVersion(byte[] archive, int extra, int length, ushort version) {
        for (int offset = extra; offset < extra + length;) {
            if (ReadUInt16(archive, offset) == 0x9901) {
                archive[offset + 4] = (byte)version;
                archive[offset + 5] = (byte)(version >> 8);
                return;
            }
            offset += 4 + ReadUInt16(archive, offset + 2);
        }
        throw new InvalidOperationException("No WinZip AES extra field.");
    }

    private static byte[] StoredDeflate(byte[] content, params int[] blocks) {
        var output = new List<byte>();
        int offset = 0;
        for (int index = 0; index < blocks.Length; index++) {
            int length = blocks[index];
            output.Add((byte)(index == blocks.Length - 1 ? 1 : 0));
            output.AddRange(new[] { (byte)length, (byte)(length >> 8), (byte)~length, (byte)(~length >> 8) });
            output.AddRange(content.Skip(offset).Take(length));
            offset += length;
        }
        return output.ToArray();
    }

    /// <summary>A one-member ZIP whose Deflate payload is encrypted with traditional ZipCrypto (APPNOTE 6.1).</summary>
    private static byte[] ZipCryptoArchive(string name, byte[] content, byte[] deflated) {
        uint crc = Crc32(content);
        uint[] keys = { 0x12345678, 0x23456789, 0x34567890 };
        foreach (byte value in Encoding.UTF8.GetBytes(Password)) UpdateKeys(keys, value);
        var plain = new byte[12 + deflated.Length];
        for (int index = 0; index < 11; index++) plain[index] = (byte)(index * 37 + 11);
        plain[11] = (byte)(crc >> 24);
        Buffer.BlockCopy(deflated, 0, plain, 12, deflated.Length);
        var cipher = new byte[plain.Length];
        for (int index = 0; index < plain.Length; index++) {
            uint temp = (keys[2] | 2) & 0xFFFF;
            cipher[index] = (byte)(plain[index] ^ (byte)((temp * (temp ^ 1)) >> 8));
            UpdateKeys(keys, plain[index]);
        }

        byte[] nameBytes = Encoding.UTF8.GetBytes(name);
        var zip = new MemoryStream();
        var writer = new BinaryWriter(zip);
        void Common() {
            writer.Write((ushort)20); writer.Write((ushort)1); writer.Write((ushort)8);
            writer.Write((ushort)0); writer.Write((ushort)0x21);
            writer.Write(crc); writer.Write((uint)cipher.Length); writer.Write((uint)content.Length);
            writer.Write((ushort)nameBytes.Length); writer.Write((ushort)0);
        }
        writer.Write(0x04034b50u);
        Common();
        writer.Write(nameBytes);
        writer.Write(cipher);
        long directory = zip.Position;
        writer.Write(0x02014b50u);
        writer.Write((ushort)20);
        Common();
        writer.Write((ushort)0); writer.Write((ushort)0); writer.Write((ushort)0); writer.Write(0u); writer.Write(0u);
        writer.Write(nameBytes);
        long directoryEnd = zip.Position;
        writer.Write(0x06054b50u);
        writer.Write((ushort)0); writer.Write((ushort)0); writer.Write((ushort)1); writer.Write((ushort)1);
        writer.Write((uint)(directoryEnd - directory)); writer.Write((uint)directory); writer.Write((ushort)0);
        writer.Flush();
        return zip.ToArray();
    }

    /// <summary>Decrypts the start of a ZipCrypto payload without the library's own cipher.</summary>
    internal static byte[] DecryptZipCrypto(byte[] archive, long payload, int count, string password) {
        uint[] keys = { 0x12345678, 0x23456789, 0x34567890 };
        foreach (byte value in Encoding.UTF8.GetBytes(password)) UpdateKeys(keys, value);
        var plain = new byte[count];
        for (int index = 0; index < count; index++) {
            uint temp = (keys[2] | 2) & 0xFFFF;
            plain[index] = (byte)(archive[payload + index] ^ (byte)((temp * (temp ^ 1)) >> 8));
            UpdateKeys(keys, plain[index]);
        }
        return plain;
    }

    private static void UpdateKeys(uint[] keys, byte value) {
        keys[0] = Crc32Byte(keys[0], value);
        keys[1] = (keys[1] + (keys[0] & 0xFF)) * 134775813 + 1;
        keys[2] = Crc32Byte(keys[2], (byte)(keys[1] >> 24));
    }

    private static uint Crc32Byte(uint crc, byte value) {
        crc ^= value;
        for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? 0xEDB88320 ^ (crc >> 1) : crc >> 1;
        return crc;
    }

    internal static uint Crc32(byte[] data) {
        uint crc = 0xFFFFFFFF;
        foreach (byte value in data) {
            crc ^= value;
            for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? 0xEDB88320 ^ (crc >> 1) : crc >> 1;
        }
        return ~crc;
    }

    internal static ushort ReadUInt16(byte[] data, int offset) => (ushort)(data[offset] | data[offset + 1] << 8);
    private static uint ReadUInt32(byte[] data, int offset) => (uint)(data[offset] | data[offset + 1] << 8 | data[offset + 2] << 16 | data[offset + 3] << 24);
    private static void WriteUInt32(byte[] data, int offset, uint value) {
        for (int index = 0; index < 4; index++) data[offset + index] = (byte)(value >> (8 * index));
    }

    private static byte[] ReadFixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentZipEncryption", name));

    private static byte[] ReadInput(string name) => name == "-"
        ? ReadInput("text.txt")
        : File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentZipEncryption", "inputs", name));
}
