namespace OfficeIMO.OneNote.Tests;

public sealed class FileHeaderTests {
    [Theory]
    [InlineData("testOneNote.one")]
    [InlineData("testOneNote2016.one")]
    [InlineData("testOneNoteEmbeddedWordDoc.one")]
    public void ReadsDesktopRevisionStoreHeaders(string fileName) {
        string path = FixturePath(fileName);

        OneNoteFileHeader header = OneNoteFileProbe.ReadHeader(path);

        Assert.Equal(OneNoteFileKind.Section, header.FileKind);
        Assert.Equal(OneNoteStorageFormat.RevisionStore, header.StorageFormat);
        Assert.NotEqual(Guid.Empty, header.FileId);
        Assert.NotEqual(Guid.Empty, header.FileVersionId);
        Assert.True(header.TransactionCount > 0);
        Assert.Equal((ulong)new FileInfo(path).Length, header.ExpectedFileLength);
        Assert.NotNull(header.RootFileNodeList);
        Assert.NotNull(header.TransactionLog);
    }

    [Theory]
    [InlineData("testOneNoteFromOffice365.one")]
    [InlineData("testOneNoteFromOffice365-2.one")]
    public void ReadsFileSynchronizationPackageHeaders(string fileName) {
        string path = FixturePath(fileName);

        OneNoteFileHeader header = OneNoteFileProbe.ReadHeader(path);

        Assert.Equal(OneNoteFileKind.Section, header.FileKind);
        Assert.Equal(OneNoteStorageFormat.FileSynchronizationPackage, header.StorageFormat);
        Assert.NotEqual(Guid.Empty, header.FileId);
        Assert.NotNull(header.StorageIndexId);
        Assert.NotEqual(Guid.Empty, header.StorageIndexId!.Identifier);
        Assert.NotNull(header.CellSchemaId);
    }

    [Fact]
    public async Task AsyncProbeRestoresSeekableStreamPosition() {
        byte[] bytes = File.ReadAllBytes(FixturePath("testOneNote.one"));
        using (var stream = new MemoryStream(bytes)) {
            stream.Position = 37;

            OneNoteFileHeader header = await OneNoteFileProbe.ReadHeaderAsync(stream);

            Assert.Equal(OneNoteStorageFormat.RevisionStore, header.StorageFormat);
            Assert.Equal(37, stream.Position);
        }
    }

    [Fact]
    public void RejectsInputOverConfiguredLimitBeforeParsing() {
        string path = FixturePath("testOneNote.one");
        var options = new OneNoteLoadOptions { MaxInputBytes = 1024 };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => OneNoteFileProbe.ReadHeader(path, options));

        Assert.Contains("MaxInputBytes", exception.Message);
        Assert.Equal(nameof(OneNoteLoadOptions.MaxInputBytes), exception.LimitName);
    }

    [Fact]
    public void RejectsUnknownFormatWithStableErrorCode() {
        using (var stream = new MemoryStream(new byte[1024])) {
            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() => OneNoteFileProbe.ReadHeader(stream));

            Assert.Equal("ONENOTE_UNKNOWN_FILE_FORMAT", exception.Code);
            Assert.Equal(48, exception.Offset);
        }
    }

    [Fact]
    public void RejectsTruncatedDesktopHeader() {
        byte[] bytes = File.ReadAllBytes(FixturePath("testOneNote.one"));
        Array.Resize(ref bytes, 512);
        using (var stream = new MemoryStream(bytes)) {
            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() => OneNoteFileProbe.ReadHeader(stream));

            Assert.Equal("ONENOTE_TRUNCATED_STRUCTURE", exception.Code);
        }
    }

    [Theory]
    [InlineData("testOneNote.one")]
    [InlineData("testOneNote2016.one")]
    [InlineData("testOneNoteEmbeddedWordDoc.one")]
    public void ReadsValidatedRootFileNodeList(string fileName) {
        OneNoteRevisionStore store = OneNoteRevisionStore.Load(FixturePath(fileName));

        Assert.NotEmpty(store.RootFileNodeList.Fragments);
        Assert.NotEmpty(store.RootFileNodeList.Nodes);
        Assert.Equal(0U, store.RootFileNodeList.Fragments[0].Sequence);
        Assert.Contains(store.RootFileNodeList.Nodes, node => node.Id == OneNoteFileNodeId.ObjectSpaceManifestRoot);
        Assert.Contains(store.RootFileNodeList.Nodes, node => node.Id == OneNoteFileNodeId.ObjectSpaceManifestListReference);
        Assert.All(store.RootFileNodeList.Nodes, node => Assert.True(node.Size >= 4));
        Assert.True(store.FileNodeLists.Count > 1);
        Assert.Contains(store.FileNodeLists.SelectMany(list => list.Nodes), node => node.Id == OneNoteFileNodeId.RevisionManifestListStart);
        Assert.Contains(store.FileNodeLists.SelectMany(list => list.Nodes), node => node.Id == OneNoteFileNodeId.ObjectGroupStart);
        Assert.NotEmpty(store.Revisions);
        Assert.NotEmpty(store.Objects);
        Assert.Contains(store.Objects, item => item.PropertySet != null);
    }

    [Fact]
    public void RevisionStoreReaderRestoresStreamPosition() {
        byte[] bytes = File.ReadAllBytes(FixturePath("testOneNote.one"));
        using (var stream = new MemoryStream(bytes)) {
            stream.Position = 113;

            OneNoteRevisionStore store = OneNoteRevisionStore.Load(stream);

            Assert.NotEmpty(store.RootFileNodeList.Nodes);
            Assert.Equal(113, stream.Position);
        }
    }

    [Fact]
    public void TransactionLogCountMatchesMaterializedRootList() {
        string path = FixturePath("testOneNote.one");
        using (var stream = File.OpenRead(path)) {
            var options = new OneNoteLoadOptions();
            OneNoteFileHeader header = OneNoteFileProbe.ReadHeader(stream, options);
            IReadOnlyDictionary<uint, int> counts = OneNoteTransactionLogReader.Read(stream, header, options);
            OneNoteRevisionStore store = OneNoteRevisionStore.Load(stream, options);

            Assert.Equal(store.RootFileNodeList.Nodes.Count, counts[store.RootFileNodeList.Id]);
            Assert.All(store.FileNodeLists, list => Assert.Equal(list.Nodes.Count, counts[list.Id]));
        }
    }

    [Fact]
    public void OversizedTransactionLogFragmentFailsWithBoundedFormatError() {
        var header = new OneNoteFileHeader {
            TransactionLog = new OneNoteFileChunkReference(0, uint.MaxValue),
            TransactionCount = 1,
            ExpectedFileLength = uint.MaxValue
        };

        OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() =>
            OneNoteTransactionLogReader.Read(
                new MemoryStream(),
                header,
                new OneNoteLoadOptions { MaxInputBytes = long.MaxValue }));

        Assert.Equal("ONENOTE_TRANSACTION_FRAGMENT_SIZE", exception.Code);
        Assert.Equal(0, exception.Offset);
    }

    [Fact]
    public void RootValidationAcceptsStructuralFragmentTerminator() {
        var nodes = new[] {
            Node(OneNoteFileNodeId.ObjectSpaceManifestListReference),
            Node(OneNoteFileNodeId.ObjectSpaceManifestRoot),
            Node(OneNoteFileNodeId.ChunkTerminator)
        };
        var root = new OneNoteFileNodeList(0x10, Array.Empty<OneNoteFileNodeListFragment>(), nodes);

        OneNoteRevisionStoreReader.ValidateRootList(root, OneNoteFileKind.Section);
    }

    [Fact]
    public void FileNodeListAcrossFragmentsDoesNotCountChunkTerminators() {
        // The transaction log commits three nodes; the first fragment ends with ChunkTerminatorFND after two of them.
        byte[] first = FileNodeListFragment(0, new OneNoteFileChunkReference(48, 40),
            OneNoteFileNodeId.ObjectGroupStart, OneNoteFileNodeId.GlobalIdTableStart2, OneNoteFileNodeId.ChunkTerminator);
        byte[] second = FileNodeListFragment(1, new OneNoteFileChunkReference(ulong.MaxValue, 0), OneNoteFileNodeId.ObjectGroupEnd);
        using (var stream = new MemoryStream(first.Concat(second).ToArray())) {
            OneNoteFileNodeList list = OneNoteFileNodeListReader.Read(
                stream,
                new OneNoteFileChunkReference(0, (uint)first.Length),
                (ulong)stream.Length,
                new Dictionary<uint, int> { [0x10] = 3 },
                new OneNoteLoadOptions(),
                new OneNoteReferencedBytes((ulong)stream.Length));

            Assert.Equal(
                new[] { OneNoteFileNodeId.ObjectGroupStart, OneNoteFileNodeId.GlobalIdTableStart2, OneNoteFileNodeId.ObjectGroupEnd },
                list.Nodes.Select(node => (OneNoteFileNodeId)node.RawId));
            Assert.Equal(new[] { 3, 1 }, list.Fragments.Select(fragment => fragment.Nodes.Count));
        }
    }

    [Fact]
    public void RevisionStoreReaderReconstructsPackageEncoding() {
        OneNoteRevisionStore store = OneNoteRevisionStore.Load(FixturePath("testOneNoteFromOffice365.one"));

        Assert.Equal(OneNoteStorageFormat.FileSynchronizationPackage, store.Header.StorageFormat);
        Assert.NotEmpty(store.Revisions);
        Assert.NotEmpty(store.Objects);
        Assert.Contains(store.Objects, item => item.PropertySet != null);
    }

    private static string FixturePath(string fileName) => Path.Combine(AppContext.BaseDirectory, "Fixtures", fileName);

    private static byte[] FileNodeListFragment(uint sequence, OneNoteFileChunkReference next, params OneNoteFileNodeId[] nodes) {
        using (var stream = new MemoryStream())
        using (var writer = new BinaryWriter(stream)) {
            writer.Write(0xA4567AB1F5F7F4C4UL);
            writer.Write(0x10U);
            writer.Write(sequence);
            // Four-byte inline nodes with the reserved bit set.
            foreach (OneNoteFileNodeId id in nodes) writer.Write((uint)id | 4U << 10 | 0x80000000U);
            writer.Write(next.Offset);
            writer.Write(next.Length);
            writer.Write(0x8BC215C38233BA4BUL);
            writer.Flush();
            return stream.ToArray();
        }
    }

    private static OneNoteFileNode Node(OneNoteFileNodeId id) =>
        new OneNoteFileNode((ushort)id, 4, 0, 0, OneNoteFileNodeBaseType.Inline, 0, null, Array.Empty<byte>());
}
