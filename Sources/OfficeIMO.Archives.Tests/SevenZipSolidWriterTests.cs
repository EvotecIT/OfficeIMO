namespace OfficeIMO.Archives.Tests;

public sealed class SevenZipSolidWriterTests {
    [Theory]
    [InlineData(ArchiveCompression.Stored)]
    [InlineData(ArchiveCompression.Lzma2)]
    [InlineData(ArchiveCompression.Lzma)]
    public void SolidWriterPreservesAuthoredOrderAndKeepsSelectedMembersInOneFolder(ArchiveCompression method) {
        var stamp = new DateTimeOffset(2024, 3, 14, 9, 26, 53, TimeSpan.Zero).AddTicks(1122);
        byte[] first = new byte[3072];
        new Random(463).NextBytes(first);
        byte[] second = first.Concat(Enumerable.Repeat((byte)44, 11)).ToArray();
        byte[] third = Enumerable.Repeat((byte)31, 19).ToArray();
        byte[] plain = first.Concat(second).Concat(third).ToArray();
        ArchiveWriteEntry[] entries = {
            ArchiveWriteEntry.File("z-first.bin", first),
            ArchiveWriteEntry.File("b-empty.bin", Array.Empty<byte>()),
            ArchiveWriteEntry.Directory("tree"),
            ArchiveWriteEntry.File("tree/Café.bin", () => new ZipArchiveWriterTests.NonSeekableStream(second), stamp,
                unixMode: 0x1E4),
            ArchiveWriteEntry.File("d-empty.bin", Array.Empty<byte>()),
            ArchiveWriteEntry.File("a-tail.bin", third)
        };
        var options = new SevenZipArchiveWriterOptions { Solid = true, Compression = method };
        using var fixtures = new ArchiveFixtures();
        using var stream = new ZipArchiveWriterTests.NonSeekableWriteStream();
        stream.WriteByte(17);
        TestArchives.Write(ArchiveFormat.SevenZip, fixtures.Destination, entries, options);
        TestArchives.Write(ArchiveFormat.SevenZip, stream, entries, options);
        byte[] encoded = File.ReadAllBytes(fixtures.Destination);
        Assert.Equal(new byte[] { 17 }.Concat(encoded), stream.ToArray());

        using var inspection = ArchiveReader.Open(fixtures.Destination);
        Assert.Equal(new[] { "z-first.bin", "b-empty.bin", "tree", "tree/Café.bin", "d-empty.bin", "a-tail.bin" },
            inspection.Entries.Select(entry => entry.RawName));
        Assert.Equal(ArchiveEntryKind.Directory, inspection.Entries[2].Kind);
        Assert.Equal(stamp, inspection.Entries[3].LastWriteTime);
        Assert.Equal(0x1e4, inspection.Entries[3].UnixMode);
        Assert.Equal(new int?[] { 0, null, null, 0, null, 0 }, inspection.Entries.Select(entry => entry.FolderOrdinal));

        int[] selection = { 5, 3 };
        ArchiveReadPlan plan = inspection.PlanRead(selection);
        Assert.Equal(1, plan.SevenZipFolderCount);
        Assert.Equal(plain.Length, plan.DecodedBytes);
        Assert.Equal(second.Length + third.Length, plan.SelectedBytes);
        using var batch = inspection.ReadMembers(selection, second.Length + third.Length);
        Assert.Equal(plain.Length, batch.DecodedBytes);
        Assert.Equal(selection, batch.Members.Select(member => member.Entry.Ordinal));
        Assert.Equal(third, ReadAll(batch.Members[0].Content));
        Assert.Equal(second, ReadAll(batch.Members[1].Content));

        if (method == ArchiveCompression.Stored) {
            Assert.Equal(plain.Length, plan.CompressedPayloadBytes);
            Assert.Equal(plain, encoded.Skip(32).Take(plain.Length));
        } else {
            Assert.InRange(plan.CompressedPayloadBytes, 1, plain.Length - 1);
            if (method == ArchiveCompression.Lzma2) {
                Assert.Equal(0xe0, encoded[32]);
                Assert.Equal(plain.Length, (encoded[33] << 8) + encoded[34] + 1);
                int packedChunkBytes = (encoded[35] << 8) + encoded[36] + 1;
                Assert.Equal(6 + packedChunkBytes + 1, plan.CompressedPayloadBytes);
                Assert.Equal(0, encoded[38 + packedChunkBytes]);
            }
        }
    }

    [Fact]
    public void RefusedSelectionLeavesTheExpansionBudgetForOtherMembers() {
        using var stream = new MemoryStream();
        TestArchives.Write(ArchiveFormat.SevenZip, stream, new[] {
            ArchiveWriteEntry.File("a", new byte[1]), ArchiveWriteEntry.File("b", new byte[2]), ArchiveWriteEntry.File("c", new byte[1])
        }, new SevenZipArchiveWriterOptions { Compression = ArchiveCompression.Stored, Solid = true, SolidBlockSize = 3 });
        stream.Position = 0;
        using var reader = ArchiveReader.Open(stream, new ArchiveReaderOptions {
            MaxExpandedBytes = 6, OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxSelectedBytes = 2 })
        });
        Assert.Equal(new int?[] { 0, 0, 1 }, reader.Entries.Select(entry => entry.FolderOrdinal));
        reader.CopyTo(0, new MemoryStream());
        Assert.Equal("Operation.MaxSelectedBytes", Assert.Throws<OfficeLimitExceededException>(() => reader.CopyTo(1, new MemoryStream())).LimitName);
        using var last = new MemoryStream();
        reader.CopyTo(2, last);
        Assert.Equal(1, last.Length);
    }

    [Fact]
    public void SolidLzma2PreservesTwoChunksAcrossASplitMemberAndFinishesASingleStream() {
        byte[] first = Enumerable.Repeat((byte)7, 65519).ToArray();
        byte[] second = Enumerable.Repeat((byte)13, 51).ToArray();
        ArchiveWriteEntry[] entries = { ArchiveWriteEntry.File("first.bin", first), ArchiveWriteEntry.File("second.bin", second) };
        using var stream = new MemoryStream();
        TestArchives.Write(ArchiveFormat.SevenZip, stream, entries, new SevenZipArchiveWriterOptions {
            Solid = true, Compression = ArchiveCompression.Lzma2, CompressionLevel = ArchiveCompressionLevel.Fastest
        });
        byte[] encoded = stream.ToArray();
        Assert.Equal(0xe0, encoded[32]);
        Assert.Equal(65536, (encoded[33] << 8) + encoded[34] + 1);
        int next = 38 + (encoded[35] << 8) + encoded[36] + 1;
        Assert.Equal(34, (encoded[next + 1] << 8) + encoded[next + 2] + 1);
        Assert.Equal(0, encoded[32 + (int)BitConverter.ToUInt64(encoded, 12) - 1]);
        using var inspection = ArchiveReader.Open(stream);
        using var batch = inspection.ReadMembers(new[] { 1 }, second.Length);
        Assert.Equal(second, ReadAll(Assert.Single(batch.Members).Content));
    }

    [Theory]
    [InlineData(ArchiveCompression.Lzma, null)]
    [InlineData(ArchiveCompression.Lzma2, null)]
    [InlineData(ArchiveCompression.Lzma2, "secret")]
    public void FilesShareBoundedFoldersAndEachReadsOnItsOwn(ArchiveCompression method, string? password) {
        var random = new Random(91);
        byte[][] contents = new[] { 400, 500, 0, 200, 5000, 1, 999 }.Select(size => {
            var content = new byte[size];
            random.NextBytes(content);
            return content;
        }).ToArray();
        using var stream = new MemoryStream();
        TestArchives.Write(ArchiveFormat.SevenZip, stream, contents.Select((content, index) => ArchiveWriteEntry.File(index + ".bin", content)).ToArray(),
            new SevenZipArchiveWriterOptions { Compression = method, SolidBlockSize = 1000, Password = password });

        using ArchiveReader reader = ArchiveReader.Open(stream, new ArchiveReaderOptions { Password = password });
        // A file is never split: the one larger than a block has a folder to itself.
        Assert.Equal(new int?[] { 0, 0, null, 1, 2, 3, 3 }, reader.Entries.Select(entry => entry.FolderOrdinal));
        Assert.Equal(contents, reader.ReadFiles().Select(file => file.Bytes.ToArray()));
        // Out of order and more than once, across folders.
        foreach (int index in new[] { 6, 1, 0, 1, 4, 5, 6, 2, 3 }) {
            Assert.Equal(contents[index], ReadAll(reader.OpenRead(index)));
            using var copy = new MemoryStream();
            reader.CopyTo(index, copy);
            Assert.Equal(contents[index], copy.ToArray());
        }
    }

    [Fact]
    public void SolidLzma2EmitsNoPackedStreamForAnAllEmptyArchive() {
        ArchiveWriteEntry[] entries = {
            ArchiveWriteEntry.File("empty-a.bin", Array.Empty<byte>()),
            ArchiveWriteEntry.Directory("tree"),
            ArchiveWriteEntry.File("empty-b.bin", Array.Empty<byte>())
        };
        using var stream = new MemoryStream();
        TestArchives.Write(ArchiveFormat.SevenZip, stream, entries, new SevenZipArchiveWriterOptions {
            Solid = true, Compression = ArchiveCompression.Lzma2, CompressHeader = false
        });
        Assert.Equal(0UL, BitConverter.ToUInt64(stream.ToArray(), 12));
        using var inspection = ArchiveReader.Open(stream);
        Assert.Equal(new[] { ArchiveEntryKind.File, ArchiveEntryKind.Directory, ArchiveEntryKind.File },
            inspection.Entries.Select(entry => entry.Kind));
        Assert.All(inspection.Entries, entry => Assert.Null(entry.FolderOrdinal));
    }

    [Fact]
    public void SolidWriterRejectsCaseCollisionsBeforePublishing() {
        ArchiveWriteEntry[] entries = {
            ArchiveWriteEntry.File("First.bin", new byte[] { 1 }),
            ArchiveWriteEntry.File("first.bin", new byte[] { 2 })
        };
        using var stream = new MemoryStream();
        stream.WriteByte(42);
        Assert.Throws<InvalidDataException>(() =>
            TestArchives.Write(ArchiveFormat.SevenZip, stream, entries, new SevenZipArchiveWriterOptions { Solid = true, Compression = ArchiveCompression.Lzma2 }));
        Assert.Equal(new byte[] { 42 }, stream.ToArray());
    }

    [Fact]
    public void AFolderLargerThan256MiBIsLimitedOnlyByTheCaller() {
        const long Large = 257L * 1024 * 1024;
        byte[] tail = { 7, 1, 7 };
        using var archive = new MemoryStream();
        TestArchives.Write(ArchiveFormat.SevenZip, archive, new[] {
            ArchiveWriteEntry.File("large.bin", () => new ZeroStream(Large)), ArchiveWriteEntry.File("tail.bin", tail)
        }, new SevenZipArchiveWriterOptions {
            SolidBlockSize = long.MaxValue, Compression = ArchiveCompression.Lzma2, CompressionLevel = ArchiveCompressionLevel.Fastest
        });

        // The default member limit refuses to read the declared size.
        using ArchiveReader defaults = ArchiveReader.Open(archive);
        Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes),
            Assert.Throws<OfficeLimitExceededException>(() => defaults.OpenRead(0)).LimitName);
        var options = new ArchiveReaderOptions();
        options.UseTrustedInputLimits();
        using ArchiveReader reader = ArchiveReader.Open(archive, options);
        Assert.Equal(Large, reader.Entries[0].Length);
        Assert.Equal(tail, ReadAll(reader.OpenRead(1)));
    }

    /// <summary>A long run of zero bytes that occupies no memory.</summary>
    private sealed class ZeroStream(long length) : Stream {
        private long _position;
        public override int Read(byte[] buffer, int offset, int count) {
            int read = (int)Math.Min(count, length - _position);
            Array.Clear(buffer, offset, read);
            _position += read;
            return read;
        }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => _position; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private static byte[] ReadAll(Stream stream) {
        using var output = new MemoryStream();
        stream.CopyTo(output);
        return output.ToArray();
    }
}
