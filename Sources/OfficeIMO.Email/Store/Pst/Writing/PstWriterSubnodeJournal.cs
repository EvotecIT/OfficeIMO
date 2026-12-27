namespace OfficeIMO.Email.Store;

/// <summary>Append-only sorted subnode source kept off the managed heap.</summary>
internal sealed class PstWriterSubnodeJournal : IDisposable {
    private const int RecordLength = 20;
    private readonly PstWriterWorkingFile _records;
    private readonly byte[] _record = new byte[RecordLength];
    private uint _lastNid;

    internal PstWriterSubnodeJournal(PstWriterWorkingFile records) {
        _records = records;
    }

    internal int Count => checked((int)(_records.Length / RecordLength));

    internal void Add(PstWriterSubnode value) {
        if (_records.Length > 0 && value.Nid <= _lastNid) {
            throw new InvalidDataException("PST subnode journal entries must have unique ascending NIDs.");
        }
        EmailBinary.WriteUInt32(_record, 0, value.Nid);
        EmailBinary.WriteUInt64(_record, 4, value.DataBid);
        EmailBinary.WriteUInt64(_record, 12, value.SubnodeBid);
        _records.WriteRecord(_records.Length, _record);
        _lastNid = value.Nid;
    }

    internal IEnumerable<PstWriterSubnode> ReadAll() {
        for (long offset = 0; offset < _records.Length; offset += RecordLength) {
            _records.ReadRecord(offset, _record);
            yield return new PstWriterSubnode(EmailBinary.ReadUInt32(_record, 0),
                EmailBinary.ReadUInt64(_record, 4), EmailBinary.ReadUInt64(_record, 12));
        }
    }

    public void Dispose() => _records.Dispose();
}
