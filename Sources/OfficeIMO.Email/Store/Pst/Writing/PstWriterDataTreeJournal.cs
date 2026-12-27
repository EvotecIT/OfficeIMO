namespace OfficeIMO.Email.Store;

/// <summary>Temporary fixed-record data-tree level used to bound large attachment indexing.</summary>
internal sealed class PstWriterDataTreeJournal : IDisposable {
    private const int RecordLength = 12;
    private readonly PstWriterWorkingFile _records;
    private readonly byte[] _record = new byte[RecordLength];

    internal PstWriterDataTreeJournal(PstWriterWorkingFile records) {
        _records = records;
    }

    internal int Count => checked((int)(_records.Length / RecordLength));

    internal void Add(ulong bid, uint length) {
        EmailBinary.WriteUInt64(_record, 0, bid);
        EmailBinary.WriteUInt32(_record, 8, length);
        _records.WriteRecord(_records.Length, _record);
    }

    internal PstWriterDataTreeReference Read(int index) {
        _records.ReadRecord(index * (long)RecordLength, _record);
        return new PstWriterDataTreeReference(EmailBinary.ReadUInt64(_record, 0), EmailBinary.ReadUInt32(_record, 8));
    }

    public void Dispose() => _records.Dispose();
}

internal readonly struct PstWriterDataTreeReference {
    internal PstWriterDataTreeReference(ulong bid, uint length) {
        Bid = bid;
        Length = length;
    }
    internal ulong Bid { get; }
    internal uint Length { get; }
}
