namespace OfficeIMO.Email.Store;

/// <summary>Disk-backed NBT source with bounded external sorting.</summary>
internal sealed class PstWriterNodeJournal : IDisposable {
    private const int RecordLength = 24;
    private readonly PstWriterWorkingFile _records;
    private readonly PstWriterRecordSorter<PstWriterNode> _sorter;
    private readonly byte[] _record = new byte[RecordLength];
    private readonly uint[] _maximumIndexes = Enumerable.Repeat(0x400U, 32).ToArray();

    internal PstWriterNodeJournal(string path, bool resume = false, long recordCount = 0) {
        _records = new PstWriterWorkingFile(path, resume);
        _sorter = new PstWriterRecordSorter<PstWriterNode>(path,
            (left, right) => left.Nid.CompareTo(right.Nid), Write, Read);
        if (resume) {
            long length = checked(recordCount * RecordLength);
            if (_records.Length < length) throw new InvalidDataException("The PST node journal is truncated.");
            _records.SetLength(length);
        }
        _maximumIndexes[2] = 0x400;
        _maximumIndexes[3] = 0x4000;
        _maximumIndexes[4] = 0x10000;
        _maximumIndexes[8] = 0x8000;
        if (resume) {
            foreach (PstWriterNode node in ReadAll()) RecordIndex(node);
        }
    }

    internal int Count => checked((int)(_records.Length / RecordLength));
    internal IReadOnlyList<uint> MaximumIndexes => _maximumIndexes;

    internal void Add(PstWriterNode node) {
        EmailBinary.WriteUInt32(_record, 0, node.Nid);
        EmailBinary.WriteUInt32(_record, 4, node.ParentNid);
        EmailBinary.WriteUInt64(_record, 8, node.DataBid);
        EmailBinary.WriteUInt64(_record, 16, node.SubnodeBid);
        _records.WriteRecord(_records.Length, _record);
        RecordIndex(node);
    }

    /// <summary>Drops the nodes added after the first <paramref name="count"/>.</summary>
    internal void Truncate(int count) {
        long length = checked(count * (long)RecordLength);
        if (length > _records.Length) throw new ArgumentOutOfRangeException(nameof(count));
        _records.SetLength(length);
    }

    internal IEnumerable<PstWriterNode> ReadSorted(int maximumRecordsInMemory) =>
        _sorter.Sort(ReadAll(), Count, maximumRecordsInMemory);

    internal void Flush(bool durable) => _records.Flush(durable);

    internal void PreserveOnDispose() => _records.PreserveOnDispose();

    private void RecordIndex(PstWriterNode node) {
        int type = checked((int)(node.Nid & 0x1F));
        _maximumIndexes[type] = Math.Max(_maximumIndexes[type], node.Nid >> 5);
    }

    private IEnumerable<PstWriterNode> ReadAll() {
        var record = new byte[RecordLength];
        for (long offset = 0; offset < _records.Length; offset += RecordLength) {
            _records.ReadRecord(offset, record);
            yield return new PstWriterNode(EmailBinary.ReadUInt32(record, 0), EmailBinary.ReadUInt32(record, 4),
                EmailBinary.ReadUInt64(record, 8), EmailBinary.ReadUInt64(record, 16));
        }
    }

    private static void Write(BinaryWriter writer, PstWriterNode node) {
        writer.Write(node.Nid);
        writer.Write(node.ParentNid);
        writer.Write(node.DataBid);
        writer.Write(node.SubnodeBid);
    }

    private static PstWriterNode Read(BinaryReader reader) => new PstWriterNode(
        reader.ReadUInt32(), reader.ReadUInt32(), reader.ReadUInt64(), reader.ReadUInt64());

    public void Dispose() => _records.Dispose();
}
