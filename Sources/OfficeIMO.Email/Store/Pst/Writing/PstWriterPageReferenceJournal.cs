namespace OfficeIMO.Email.Store;

/// <summary>Temporary fixed-record B-tree level used while constructing large indexes.</summary>
internal sealed class PstWriterPageReferenceJournal : IDisposable {
    private const int RecordLength = 24;
    private readonly PstWriterWorkingFile _records;
    private readonly byte[] _record = new byte[RecordLength];

    internal PstWriterPageReferenceJournal(PstWriterWorkingFile records) {
        _records = records;
    }

    internal int Count => checked((int)(_records.Length / RecordLength));

    internal void Add(PstWriterPageReference value) {
        EmailBinary.WriteUInt64(_record, 0, value.Key);
        EmailBinary.WriteUInt64(_record, 8, value.Bid);
        EmailBinary.WriteUInt64(_record, 16, checked((ulong)value.Offset));
        _records.WriteRecord(_records.Length, _record);
    }

    internal PstWriterPageReference Read(int index) {
        _records.ReadRecord(index * (long)RecordLength, _record);
        return new PstWriterPageReference(EmailBinary.ReadUInt64(_record, 0),
            EmailBinary.ReadUInt64(_record, 8), EmailBinary.ReadInt64(_record, 16));
    }

    public void Dispose() => _records.Dispose();
}
