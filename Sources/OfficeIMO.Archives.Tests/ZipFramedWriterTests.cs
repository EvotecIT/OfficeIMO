namespace OfficeIMO.Archives.Tests;

public sealed class ZipFramedWriterTests {
    [Theory]
    [InlineData(ArchiveCompression.BZip2, ArchiveCompressionLevel.Fastest, 3_040_489_131L, false)]
    [InlineData(ArchiveCompression.BZip2, ArchiveCompressionLevel.Fastest, 3_040_489_132L, true)]
    [InlineData(ArchiveCompression.BZip2, ArchiveCompressionLevel.Default, 3_046_654_430L, false)]
    [InlineData(ArchiveCompression.BZip2, ArchiveCompressionLevel.Default, 3_046_654_431L, true)]
    [InlineData(ArchiveCompression.BZip2, ArchiveCompressionLevel.Default, 4_278_160_000L, true)]
    [InlineData(ArchiveCompression.Zstandard, ArchiveCompressionLevel.Default, 4_278_190_079L, false)]
    [InlineData(ArchiveCompression.Zstandard, ArchiveCompressionLevel.Default, 4_278_190_080L, true)]
    public void DirectMemberDeclaresZip64BeforeReadingWhenPackedSizeMayReachZip32Limit(
        ArchiveCompression method, ArchiveCompressionLevel level, long sourceBytes, bool zip64) {
        const string name = "large.bin";
        using var output = new ZipArchiveWriterTests.NonSeekableWriteStream();
        using var source = new HeaderProbeSource(sourceBytes);
        using (var writer = new ZipArchiveWriter(output, new() { DataDescriptors = true, CompressionLevel = level }, leaveOpen: true)) {
            var failure = Assert.Throws<IOException>(() => writer.AddFile(name, source, compression: method));
            Assert.Equal(HeaderProbeSource.ReadFailure, failure.Message);
        }

        byte[] zip = output.ToArray();
        uint size = zip64 ? uint.MaxValue : 0u;
        int extraLength = zip64 ? 20 : 0;
        int frameHeader = method == ArchiveCompression.BZip2 ? 4 : 6;
        Assert.Equal(30 + name.Length + extraLength + frameHeader, zip.Length);
        Assert.Equal(0x04034b50u, BitConverter.ToUInt32(zip, 0));
        Assert.Equal(8, BitConverter.ToUInt16(zip, 6));
        Assert.Equal(ZipCode(method), BitConverter.ToUInt16(zip, 8));
        Assert.Equal(0u, BitConverter.ToUInt32(zip, 14));
        Assert.Equal(size, BitConverter.ToUInt32(zip, 18));
        Assert.Equal(size, BitConverter.ToUInt32(zip, 22));
        Assert.Equal(extraLength, BitConverter.ToUInt16(zip, 28));
        if (zip64) {
            int extra = 30 + name.Length;
            Assert.Equal(1, BitConverter.ToUInt16(zip, extra));
            Assert.Equal(16, BitConverter.ToUInt16(zip, extra + 2));
            Assert.Equal(0ul, BitConverter.ToUInt64(zip, extra + 4));
            Assert.Equal(0ul, BitConverter.ToUInt64(zip, extra + 12));
        }
    }

    [Theory]
    [InlineData(ArchiveCompression.Zstandard, ArchiveCompressionLevel.Default)]
    [InlineData(ArchiveCompression.Zstandard, ArchiveCompressionLevel.Best)]
    [InlineData(ArchiveCompression.Xz, ArchiveCompressionLevel.Fast)]
    [InlineData(ArchiveCompression.Xz, ArchiveCompressionLevel.Default)]
    [InlineData(ArchiveCompression.Xz, ArchiveCompressionLevel.Best)]
    [InlineData(ArchiveCompression.BZip2, ArchiveCompressionLevel.Default)]
    public void EachMemberIsCompressedAsInAnArchiveOfItsOwn(ArchiveCompression method, ArchiveCompressionLevel level) {
        // Sizes go up, down and up again, so members follow both smaller ones, which needed shorter buffers, and larger ones
        // that filled more of the encoder's tables.
        byte[][] sources = new[] { 5, 500, 300_000, 900, 20_000, 901, 140_000 }.Select(length => {
            var random = new Random(length);
            return Enumerable.Range(0, length).Select(_ => (byte)"etaoin shrdlu"[random.Next(13)]).ToArray();
        }).ToArray();
        List<byte[]> packed = PackedMembers(method, level, sources);
        Assert.Equal(sources.Length, packed.Count);
        for (int index = 0; index < sources.Length; index++)
            Assert.Equal(Assert.Single(PackedMembers(method, level, sources[index])), packed[index]);
    }

    private static List<byte[]> PackedMembers(ArchiveCompression method, ArchiveCompressionLevel level, params byte[][] sources) {
        using var output = new MemoryStream();
        using (var writer = new ZipArchiveWriter(output, new() { CompressionLevel = level }, leaveOpen: true)) {
            for (int index = 0; index < sources.Length; index++) writer.AddFile("member" + index, sources[index], method);
        }
        byte[] zip = output.ToArray();
        var packed = new List<byte[]>();
        for (int header = 0; BitConverter.ToUInt32(zip, header) == 0x04034b50u;) {
            int data = header + 30 + BitConverter.ToUInt16(zip, header + 26) + BitConverter.ToUInt16(zip, header + 28);
            int length = (int)BitConverter.ToUInt32(zip, header + 18);
            packed.Add(zip.AsSpan(data, length).ToArray());
            header = data + length;
        }
        return packed;
    }

    [Theory]
    [InlineData(ArchiveCompression.Zstandard, 63, 0xfd2fb528u, false)]
    [InlineData(ArchiveCompression.Zstandard, 63, 0xfd2fb528u, true)]
    [InlineData(ArchiveCompression.BZip2, 46, 0x39685a42u, false)]
    [InlineData(ArchiveCompression.BZip2, 46, 0x39685a42u, true)]
    public void WritesFramedMemberHeadersAndExactExtentWithOptionalSignedDescriptor(
        ArchiveCompression method, int version, uint magic, bool descriptors) {
        const string name = "zażółć.txt";
        const uint crc = 0xa20af531;
        byte[] source = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("Zstandard ZIP sample.\n", 5000)));
        using var output = new ZipArchiveWriterTests.NonSeekableWriteStream();
        using (var writer = new ZipArchiveWriter(output, new() { DataDescriptors = descriptors }, leaveOpen: true)) {
            using Stream entry = writer.CreateEntry(name, compression: method);
            for (int start = 0; start < source.Length; start += 4093)
                entry.Write(source, start, Math.Min(4093, source.Length - start));
        }

        byte[] zip = output.ToArray();
        int central = (int)BitConverter.ToUInt32(zip, zip.Length - 6);
        Assert.Equal(0x04034b50u, BitConverter.ToUInt32(zip, 0));
        Assert.Equal(0x02014b50u, BitConverter.ToUInt32(zip, central));
        Assert.Equal(version, BitConverter.ToUInt16(zip, 4));
        Assert.Equal(version, BitConverter.ToUInt16(zip, central + 6));
        int flags = descriptors ? 0x0808 : 0x0800;
        Assert.Equal(flags, BitConverter.ToUInt16(zip, 6));
        Assert.Equal(flags, BitConverter.ToUInt16(zip, central + 8));
        Assert.Equal(ZipCode(method), BitConverter.ToUInt16(zip, 8));
        Assert.Equal(ZipCode(method), BitConverter.ToUInt16(zip, central + 10));
        Assert.Equal(crc, BitConverter.ToUInt32(zip, central + 16));
        int packed = (int)BitConverter.ToUInt32(zip, central + 20);
        Assert.InRange(packed, 13, source.Length - 1);
        Assert.Equal((uint)source.Length, BitConverter.ToUInt32(zip, central + 24));
        int nameLength = BitConverter.ToUInt16(zip, 26);
        Assert.Equal(name, Encoding.UTF8.GetString(zip, 30, nameLength));
        Assert.Equal(name, Encoding.UTF8.GetString(zip, central + 46, BitConverter.ToUInt16(zip, central + 28)));
        Assert.Equal(0, BitConverter.ToUInt16(zip, 28));
        Assert.Equal(0, BitConverter.ToUInt16(zip, central + 30));
        int data = 30 + nameLength;
        Assert.Equal(magic, BitConverter.ToUInt32(zip, data));
        int frameEnd = data + packed;

        Assert.Equal(descriptors ? 0u : crc, BitConverter.ToUInt32(zip, 14));
        Assert.Equal(descriptors ? 0u : (uint)packed, BitConverter.ToUInt32(zip, 18));
        Assert.Equal(descriptors ? 0u : (uint)source.Length, BitConverter.ToUInt32(zip, 22));
        if (descriptors) {
            Assert.Equal(0x08074b50u, BitConverter.ToUInt32(zip, frameEnd));
            Assert.Equal(crc, BitConverter.ToUInt32(zip, frameEnd + 4));
            Assert.Equal((uint)packed, BitConverter.ToUInt32(zip, frameEnd + 8));
            Assert.Equal((uint)source.Length, BitConverter.ToUInt32(zip, frameEnd + 12));
        }
        Assert.Equal(central, frameEnd + (descriptors ? 16 : 0));
        var member = Assert.Single(ArchiveFormatReader.ReadZip(zip));
        Assert.Equal(name, member.RelativePath);
        Assert.Equal(source, member.Data);
    }

    [Theory]
    [InlineData(ArchiveCompression.Zstandard, 13, false)]
    [InlineData(ArchiveCompression.Zstandard, 13, true)]
    [InlineData(ArchiveCompression.BZip2, 14, false)]
    [InlineData(ArchiveCompression.BZip2, 14, true)]
    public void WritesKnownEmptyMembersAsStoreAndUnknownEmptyMembersAsACompleteStream(
        ArchiveCompression method, int emptyStreamBytes, bool descriptors) {
        using var output = new MemoryStream();
        using (var writer = new ZipArchiveWriter(output, new() {
            Compression = method, DataDescriptors = descriptors
        }, leaveOpen: true)) {
            writer.AddDirectory("tree");
            writer.AddFile("known.bin", Array.Empty<byte>());
            using var unknown = new ZipArchiveWriterTests.NonSeekableStream(Array.Empty<byte>());
            writer.AddFile("unknown.bin", unknown);
            writer.AddFile("tree/framed.bin", new byte[] { 1, 2, 3 });
            writer.AddFile("deflate.bin", new byte[] { 4, 5, 6 }, compression: ArchiveCompression.Deflate);
            writer.AddFile("store.bin", new byte[] { 7, 8, 9 }, compression: ArchiveCompression.Stored);
        }
        output.Position = 0;
        using var inspection = ArchiveReader.Open(output);
        Assert.Equal(new[] { "tree/", "known.bin", "unknown.bin", "tree/framed.bin", "deflate.bin", "store.bin" },
            inspection.Entries.Select(member => member.RawName));
        Assert.Equal(ArchiveEntryKind.Directory, inspection.Entries[0].Kind);
        Assert.Equal(new ushort?[] { 0, 0, ZipCode(method), ZipCode(method), 8, 0 }, inspection.Entries.Select(member => member.RawCompression));
        Assert.Equal(0, inspection.Entries[1].CompressedLength);
        Assert.Equal(emptyStreamBytes, inspection.Entries[2].CompressedLength);
        using Stream empty = inspection.OpenRead(2);
        Assert.Equal(-1, empty.ReadByte());
    }

    [Theory]
    [InlineData(ArchiveCompression.Zstandard, ZipEncryptionMethod.Aes256, false)]
    [InlineData(ArchiveCompression.Zstandard, ZipEncryptionMethod.WeakZipCrypto, true)]
    [InlineData(ArchiveCompression.BZip2, ZipEncryptionMethod.Aes256, true)]
    [InlineData(ArchiveCompression.BZip2, ZipEncryptionMethod.WeakZipCrypto, false)]
    [InlineData(ArchiveCompression.Xz, ZipEncryptionMethod.Aes256, false)]
    [InlineData(ArchiveCompression.Xz, ZipEncryptionMethod.Aes256, true)]
    [InlineData(ArchiveCompression.Xz, ZipEncryptionMethod.WeakZipCrypto, false)]
    [InlineData(ArchiveCompression.Xz, ZipEncryptionMethod.WeakZipCrypto, true)]
    public void EncryptsFramedMembersOfKnownUnknownAndZeroLength(ArchiveCompression method, ZipEncryptionMethod encryption, bool descriptors) {
        const string password = "zip-test";
        byte[] content = Encoding.ASCII.GetBytes(string.Concat(Enumerable.Range(0, 20_000).Select(line => $"row {line * 7919 % 1000}\n")));
        using var output = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Zip, output, new[] {
            ArchiveWriteEntry.File("bytes.bin", content),
            ArchiveWriteEntry.File("stream.bin", () => new MemoryStream(content)),
            ArchiveWriteEntry.File("empty.bin", Array.Empty<byte>()),
            ArchiveWriteEntry.File("empty-stream.bin", () => new MemoryStream())
        }, new ZipArchiveWriterOptions { Compression = method, Password = password, Encryption = encryption, DataDescriptors = descriptors });

        using var reader = ArchiveReader.Open(new MemoryStream(output.ToArray()), new() { Password = password });
        Assert.Equal(new[] { method, method }, reader.Entries.Take(2).Select(entry => entry.Compression));
        Assert.All(reader.Entries.Take(2), entry => Assert.InRange(entry.CompressedLength!.Value, 1, content.Length / 2));
        Assert.All(reader.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        Assert.Equal(new[] { content.Length, content.Length, 0, 0 }, reader.ReadFiles().Select(file => file.Bytes.Length));
        Assert.All(reader.ReadFiles().Take(2), file => Assert.True(file.Bytes.Span.SequenceEqual(content)));
        using var locked = ArchiveReader.Open(new MemoryStream(output.ToArray()));
        Assert.All(locked.Entries, entry => Assert.Equal("ZIP_PASSWORD", entry.Diagnostic?.Code));
    }

    [Theory]
    [InlineData(ArchiveCompression.Zstandard, 6, 0xfd2fb528u)]
    [InlineData(ArchiveCompression.BZip2, 4, 0x39685a42u)]
    public void FailedDirectFramedSourceLeavesOnlyTheUnfinishedMemberPrefix(ArchiveCompression method, int headerBytes, uint magic) {
        const string name = "bad.bin";
        using var output = new ZipArchiveWriterTests.NonSeekableWriteStream();
        using var source = new ZipArchiveWriterTests.FailingStream();
        using (var writer = new ZipArchiveWriter(output, new() {
            Compression = method, DataDescriptors = true
        }, leaveOpen: true)) {
            Assert.Throws<IOException>(() => writer.AddFile(name, source));
        }
        byte[] zip = output.ToArray();
        Assert.Equal(30 + name.Length + headerBytes, zip.Length);
        Assert.Equal(magic, BitConverter.ToUInt32(zip, 30 + name.Length));
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveFormatReader.ReadZip(zip));
    }

    private sealed class HeaderProbeSource(long length) : MemoryStream {
        internal const string ReadFailure = "Stopped after writing the local header.";

        public override long Length => length;
        public override int Read(byte[] buffer, int offset, int count) => throw new IOException(ReadFailure);
    }

    private static ushort ZipCode(ArchiveCompression compression) => (ushort)ZipArchiveWriter.Method(compression, nameof(compression));
}

