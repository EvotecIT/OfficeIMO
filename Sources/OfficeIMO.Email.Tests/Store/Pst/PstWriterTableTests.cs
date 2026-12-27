using OfficeIMO.Email;
using System.Globalization;

namespace OfficeIMO.Email.Store.Tests;

public sealed class PstWriterTableTests {
    [Fact]
    public void Single_and_multi_block_data_trees_round_trip_at_the_block_boundary() {
        string path = Path.Combine(Path.GetTempPath(),
            string.Concat("officeimo-pst-data-tree-", Guid.NewGuid().ToString("N"), ".pst"));
        byte[] singleBlock = Enumerable.Range(0, 8176).Select(index => (byte)(index * 17)).ToArray();
        byte[] multiBlock = Enumerable.Range(0, 8177).Select(index => (byte)(index * 29)).ToArray();
        try {
            using (var writer = new PstWriterFile(path)) {
                var nodes = new[] {
                    new PstWriterNode(0x604, 0, writer.WriteDataTree(singleBlock)),
                    new PstWriterNode(0x624, 0, writer.WriteDataTree(multiBlock))
                };
                PstWriterTreeRoot nbt = writer.WriteNodeTree(nodes);
                PstWriterTreeRoot bbt = writer.WriteBlockTree();
                writer.FinalizeFile(nbt, bbt, nodes);
            }

            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            PstHeader header = PstHeader.Read(stream, EmailStoreFormat.Pst);
            var ndb = new PstNdbReader(stream, header, EmailStoreReaderOptions.Defaults,
                CancellationToken.None);
            Dictionary<uint, PstNodeReference> stored = ndb.EnumerateNodes().ToDictionary(node => node.Nid);

            Assert.Equal(singleBlock, ndb.ReadDataTree(stored[0x604].DataBid,
                64 * 1024 * 1024, CancellationToken.None).ToArray(64 * 1024 * 1024));
            Assert.Equal(multiBlock, ndb.ReadDataTree(stored[0x624].DataBid,
                64 * 1024 * 1024, CancellationToken.None).ToArray(64 * 1024 * 1024));
        } finally {
            try { if (File.Exists(path)) File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Fact]
    public void Folder_table_row_matrix_uses_the_table_budget_by_default() {
        var options = new EmailStoreReaderOptions {
            MaxDecodedPropertyBytes = 128,
            MaxDecodedTableBytes = 4096
        };

        Assert.Equal(4096, PstTableContextReader.GetMaximumRowMatrixBytes(options, null));
        Assert.Equal(64, PstTableContextReader.GetMaximumRowMatrixBytes(options, 64));
    }

    [Fact]
    public void A_number_wider_than_its_row_is_reported_as_damage() {
        // One column of an eight-byte number, which the table declares with four bytes in a row of five.
        var info = new byte[30];
        (info[0], info[1], info[8], info[10], info[14]) = (0x7C, 1, 5, 0x40, 0x80);
        (info[22], info[25], info[28]) = ((byte)MapiPropertyType.Floating64, 0x30, 4);
        byte[] block = PstTestFileBuilder.CreateHeapBlock(new List<byte[]> {
            info, new byte[] { 0xB5, 4, 4, 0, 0x60, 0, 0, 0 }, new byte[8], new byte[] { 0, 0, 0, 0, 0x80 }
        });
        block[3] = 0x7C;
        using var stream = new MemoryStream(PstTestFileBuilder.Create());
        var ndb = new PstNdbReader(stream, PstHeader.Read(stream, EmailStoreFormat.Pst), EmailStoreReaderOptions.Defaults, default);
        var heap = new PstHeap(new ArraySegment<byte>(block), new Dictionary<uint, PstSubnodeReference>(), ndb,
            EmailStoreReaderOptions.Defaults, default);

        Assert.Throws<InvalidDataException>(() => new PstTableContextReader(heap, true, EmailStoreReaderOptions.Defaults, default).ReadRows());
    }

    [Fact]
    public void Read_limits_name_the_option_that_set_them() {
        string path = Path.Combine(Path.GetTempPath(), string.Concat("officeimo-pst-limits-", Guid.NewGuid().ToString("N"), ".pst"));
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                EmailStoreFolderId folder = writer.AddFolder("Inbox");
                for (int index = 0; index < 200; index++) {
                    var message = new EmailDocument { Subject = "Subject " + index.ToString(CultureInfo.InvariantCulture) };
                    message.Body.Text = new string('x', 8192);
                    writer.AddItem(folder, message);
                }
                writer.Complete();
            }
            AssertLimit(nameof(EmailStoreReaderOptions.MaxDecodedTableBytes), new EmailStoreReaderOptions { MaxDecodedTableBytes = 1024 },
                session => session.EnumerateItems().ToArray());
            AssertLimit(nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes),
                new EmailStoreReaderOptions { MaxDecodedPropertyBytes = 4096 },
                session => session.ReadItem(session.EnumerateItems().First()));
            AssertLimit(nameof(EmailStoreItemReadOptions.MaxDecodedPropertyBytes), new EmailStoreReaderOptions(),
                session => session.ReadItem(session.EnumerateItems().First(), new EmailStoreItemReadOptions { MaxDecodedPropertyBytes = 4096 }));
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }

        void AssertLimit(string limitName, EmailStoreReaderOptions options, Action<EmailStore> read) {
            OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => {
                using EmailStore session = EmailStore.Open(path, options);
                read(session);
            });
            Assert.Equal(limitName, error.LimitName);
        }
    }

    [Fact]
    public void Multi_block_heap_and_row_index_round_trip_more_than_one_thousand_rows() {
        using var store = new TableStore(Enumerable.Range(0, 1_500).Select(index =>
            "Subject " + index.ToString(CultureInfo.InvariantCulture)));
        byte[] tableInfo = store.Heap.GetAllocation(store.Heap.UserRoot);
        byte[] indexHeader = store.Heap.GetAllocation(EmailBinary.ReadUInt32(tableInfo, 10));
        Assert.True(indexHeader[3] >= 1);
        AssertBthAllocationLengths(store.Heap, EmailBinary.ReadUInt32(indexHeader, 4), indexHeader[3]);

        IReadOnlyList<IReadOnlyList<MapiProperty>> decoded = store.ReadRows();
        Assert.Equal(1500, decoded.Count);
        Assert.Equal("Subject 1499", decoded[1499].Single(item => item.PropertyId == 0x0037).Value);
    }

    [Fact]
    public void Full_last_row_matrix_block_ends_at_the_last_row() {
        const int rowSize = 13; // Two mandatory four-byte columns, one four-byte HNID and one bitmap byte.
        const int rowsPerBlock = 8176 / rowSize;
        using var store = new TableStore(Enumerable.Range(1, rowsPerBlock * 2)
            .Select(index => "Subject " + index.ToString(CultureInfo.InvariantCulture)));
        byte[] tableInfo = store.Heap.GetAllocation(store.Heap.UserRoot);
        Assert.Equal(rowSize, EmailBinary.ReadUInt16(tableInfo, 8));

        PstDataTree matrix = store.ReadSubnode(EmailBinary.ReadUInt32(tableInfo, 14));
        Assert.Collection(matrix.Blocks,
            first => Assert.Equal(8176, first.Length),
            last => Assert.Equal(rowsPerBlock * rowSize, last.Length));
        Assert.Equal("Subject 1256", store.ReadRows()[rowsPerBlock * 2 - 1]
            .Single(property => property.PropertyId == 0x0037).Value);
    }

    [Fact]
    public void Table_cell_storage_preserves_heap_and_subnode_values_across_spilled_blocks() {
        const int rowCount = 1_200;
        var subjects = Enumerable.Range(0, rowCount)
            .Select(index => new string((char)('A' + (index % 26)), 900) + index)
            .ToArray();
        subjects[0] = new string('A', 1_789);
        subjects[1] = new string('B', 1_790);
        using var store = new TableStore(subjects);
        Assert.True(store.HeapData.Blocks.Count > 136); // The next HN bitmap page is included.
        byte[] tableInfo = store.Heap.GetAllocation(store.Heap.UserRoot);
        ushort rowSize = EmailBinary.ReadUInt16(tableInfo, 8);
        uint rowMatrixNid = EmailBinary.ReadUInt32(tableInfo, 14);
        byte[] firstMatrixBlock = store.ReadSubnode(rowMatrixNid).GetBlock(0);
        int subjectOffset = Enumerable.Range(0, tableInfo[1]).Select(index => 22 + index * 8)
            .Where(offset => EmailBinary.ReadUInt32(tableInfo, offset) == 0x0037001F)
            .Select(offset => EmailBinary.ReadUInt16(tableInfo, offset + 4)).Single();
        uint heapCell = EmailBinary.ReadUInt32(firstMatrixBlock, subjectOffset);
        uint subnodeCell = EmailBinary.ReadUInt32(firstMatrixBlock, subjectOffset + rowSize);
        Assert.NotEqual(0u, heapCell);
        Assert.Equal(0u, heapCell & 0x1F);
        Assert.Equal(0x1Fu, subnodeCell & 0x1F);
        Assert.Equal(3580, store.Heap.GetAllocation(heapCell).Length);
        uint[] contentSubnodes = store.Subnodes.Keys.Where(nid => nid != rowMatrixNid).ToArray();
        Assert.Equal(subnodeCell, Assert.Single(contentSubnodes));
        string[] actual = store.ReadRows().Select(row =>
            Assert.IsType<string>(row.Single(property => property.PropertyId == 0x0037).Value)).ToArray();
        Assert.Equal(subjects, actual);
    }

    [Fact]
    public void Subnode_writer_rejects_a_tree_that_needs_a_second_index_level() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-subnode-limit-" + Guid.NewGuid().ToString("N"));
        try {
            using var writer = new PstWriterFile(path);
            ulong dataBid = writer.WriteDataTree(new byte[] { 1 });
            var subnodes = Enumerable.Range(1, 173_401)
                .Select(index => new PstWriterSubnode((uint)(index << 5) | 0x1F, dataBid));
            Assert.Throws<NotSupportedException>(() => PstWriterSubnodeTree.WriteSorted(writer, subnodes, 173_401));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void Full_heap_block_pads_within_the_hid_slot_and_page_limits() {
        using var heap = new PstWriterHeap(0x7C);
        var value = new byte[] { 1 };
        uint first = heap.Add(value);
        for (int index = 1; index < 2050; index++) heap.Add(value);

        IReadOnlyList<byte[]> blocks = heap.Build(first);
        Assert.Equal(2, blocks.Count);
        byte[] block = blocks[0];
        int mapOffset = EmailBinary.ReadUInt16(block, 0);
        int allocations = EmailBinary.ReadUInt16(block, mapOffset);
        Assert.InRange(allocations, 1, 2047);
        Assert.InRange(block.Length - (mapOffset + 4 + 2 * (allocations + 1)), 0, 63);
    }

    [Fact]
    public void Failed_table_write_releases_its_spill_and_row_journals() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-table-spill-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string path = Path.Combine(directory, "working.pst");
            using var writer = new PstWriterFile(path);
            var expected = new InvalidDataException("Synthetic table source rejected a row.");
            var value = new MapiProperty(0x0037, MapiPropertyType.Unicode, new string('A', 1_300));
            IEnumerable<PstWriterTableRow> Rows() {
                for (uint index = 1; index <= 300; index++) {
                    yield return new PstWriterTableRow(index, new[] { value });
                }
                Assert.Single(Directory.GetFiles(directory, "*.table-heap.*"));
                throw expected;
            }

            Assert.Same(expected, Assert.Throws<InvalidDataException>(() =>
                PstTableContextWriter.Write(writer, Rows(), 1252, new[] { value }, null, "table")));
            Assert.Empty(Directory.GetFiles(directory, "*.table-*"));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static void AssertBthAllocationLengths(PstHeap heap, uint hid, int indexLevels) {
        byte[] allocation = heap.GetAllocation(hid);
        Assert.InRange(allocation.Length, 8, 3580);
        Assert.Equal(0, allocation.Length % 8);
        if (indexLevels == 0) return;
        for (int offset = 0; offset < allocation.Length; offset += 8) {
            AssertBthAllocationLengths(heap, EmailBinary.ReadUInt32(allocation, offset + 4), indexLevels - 1);
        }
    }

    private sealed class TableStore : IDisposable {
        private readonly string _path = Path.Combine(Path.GetTempPath(),
            "officeimo-table-repair-" + Guid.NewGuid().ToString("N") + ".pst");
        private readonly FileStream _stream;
        private readonly PstNdbReader _ndb;

        internal TableStore(IEnumerable<string> subjects) {
            var subjectColumn = new MapiProperty(0x0037, MapiPropertyType.Unicode);
            using (var file = new PstWriterFile(_path)) {
                IEnumerable<PstWriterTableRow> rows = subjects.Select((value, index) =>
                    new PstWriterTableRow((uint)((index + 1) << 5) | 0x04, new[] {
                        new MapiProperty(subjectColumn.PropertyId, subjectColumn.PropertyType, value)
                    }));
                PstWriterContextResult table = PstTableContextWriter.Write(file,
                    rows, 1252, new[] { subjectColumn }, null, "table");
                var nodes = new[] { new PstWriterNode(0x60E, 0, table.DataBid, table.SubnodeBid) };
                PstWriterTreeRoot nbt = file.WriteNodeTree(nodes);
                PstWriterTreeRoot bbt = file.WriteBlockTree();
                file.FinalizeFile(nbt, bbt, nodes);
            }

            _stream = File.OpenRead(_path);
            PstHeader header = PstHeader.Read(_stream, EmailStoreFormat.Pst);
            var ndb = new PstNdbReader(_stream, header, EmailStoreReaderOptions.Defaults, default);
            PstNodeReference node = ndb.EnumerateNodes().Single(entry => entry.Nid == 0x60E);
            _ndb = ndb;
            HeapData = ndb.ReadDataTree(node.DataBid, 8 * 1024 * 1024, default);
            Subnodes = ndb.ReadSubnodes(node.SubnodeBid, default);
            Heap = new PstHeap(HeapData, Subnodes, ndb, EmailStoreReaderOptions.Defaults, default);
        }

        internal PstDataTree HeapData { get; }
        internal IReadOnlyDictionary<uint, PstSubnodeReference> Subnodes { get; }
        internal PstHeap Heap { get; }

        internal PstDataTree ReadSubnode(uint nid) => _ndb.ReadDataTree(Subnodes[nid].DataBid, 64 * 1024);

        internal IReadOnlyList<IReadOnlyList<MapiProperty>> ReadRows() =>
            new PstTableContextReader(Heap, true, EmailStoreReaderOptions.Defaults, default).ReadRows();

        public void Dispose() {
            _stream.Dispose();
            File.Delete(_path);
        }
    }
}
