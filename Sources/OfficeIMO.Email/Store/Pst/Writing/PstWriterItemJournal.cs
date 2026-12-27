using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Disk-backed folder-table rows with bounded external sorting.</summary>
internal sealed class PstWriterItemJournal : IDisposable {
    private const int RecordLength = 32;
    private readonly PstWriterWorkingFile _index;
    private readonly PstWriterWorkingFile _payload;
    private readonly BinaryWriter _payloadWriter;
    private readonly PstWriterRecordSorter<ItemRecord> _sorter;
    private readonly byte[] _record = new byte[RecordLength];

    internal PstWriterItemJournal(string pathPrefix, bool resume = false,
        long recordCount = 0, long payloadLength = 0) {
        string indexPath = string.Concat(pathPrefix, ".items");
        _index = new PstWriterWorkingFile(indexPath, resume);
        _payload = new PstWriterWorkingFile(string.Concat(pathPrefix, ".item-data"), resume);
        _payloadWriter = new BinaryWriter(_payload, Encoding.UTF8, leaveOpen: true);
        _sorter = new PstWriterRecordSorter<ItemRecord>(indexPath, Compare, WriteRecord, ReadRecord);
        if (resume) {
            long indexLength = checked(recordCount * RecordLength);
            if (_index.Length < indexLength || _payload.Length < payloadLength) {
                throw new InvalidDataException("The PST item spool is truncated.");
            }
            _index.SetLength(indexLength);
            _payload.SetLength(payloadLength);
        }
    }

    internal int Count => checked((int)(_index.Length / RecordLength));
    internal long PayloadLength => _payload.Length;

    /// <summary>Adds one row. A row that fails part way is taken back with <see cref="Truncate"/>.</summary>
    internal void Add(uint folderNid, uint nid, bool associated,
        IReadOnlyList<MapiProperty> properties) {
        long payloadOffset = _payload.Length;
        _payload.Position = payloadOffset;
        _payloadWriter.Write(properties.Count);
        foreach (MapiProperty property in properties) WriteProperty(_payloadWriter, property);
        long payloadLength = _payload.Length - payloadOffset;
        if (payloadLength > int.MaxValue) throw new NotSupportedException("One PST table row payload is too large.");
        uint flags = associated ? 1U : 0U;
        if (IsUnread(properties)) flags |= 2U;
        EmailBinary.WriteUInt32(_record, 0, folderNid);
        EmailBinary.WriteUInt32(_record, 4, nid);
        EmailBinary.WriteUInt32(_record, 8, flags);
        EmailBinary.WriteUInt64(_record, 16, checked((ulong)payloadOffset));
        EmailBinary.WriteUInt32(_record, 24, (uint)payloadLength);
        _index.WriteRecord(_index.Length, _record);
    }

    /// <summary>Drops the rows added after the first <paramref name="count"/>, whose payload ends at <paramref name="payloadLength"/>.</summary>
    internal void Truncate(int count, long payloadLength) {
        long length = checked(count * (long)RecordLength);
        if (length > _index.Length || payloadLength > _payload.Length) {
            throw new ArgumentOutOfRangeException(nameof(count));
        }
        _index.SetLength(length);
        _payload.SetLength(payloadLength);
    }

    /// <summary>Reads every spooled row in the order it was added, with its folder and kind.</summary>
    internal IEnumerable<(uint FolderNid, bool Associated, PstWriterTableRow Row)> ReadAll() {
        using (var payload = new BinaryReader(_payload, Encoding.UTF8, leaveOpen: true)) {
            foreach (ItemRecord record in ReadRecords()) {
                yield return (record.FolderNid, record.Associated, ReadRow(payload, record));
            }
        }
    }

    internal PstWriterItemSortedReader OpenSorted(int maximumRecordsInMemory) => new PstWriterItemSortedReader(
        _sorter.Sort(ReadRecords(), Count, maximumRecordsInMemory), _payload);

    internal void Flush(bool durable) {
        _payload.Flush(durable);
        _index.Flush(durable);
    }

    internal void PreserveOnDispose() {
        _index.PreserveOnDispose();
        _payload.PreserveOnDispose();
    }

    private IEnumerable<ItemRecord> ReadRecords() {
        var record = new byte[RecordLength];
        for (long offset = 0; offset < _index.Length; offset += RecordLength) {
            _index.ReadRecord(offset, record);
            yield return new ItemRecord(EmailBinary.ReadUInt32(record, 0), EmailBinary.ReadUInt32(record, 4),
                EmailBinary.ReadUInt32(record, 8), EmailBinary.ReadInt64(record, 16), EmailBinary.ReadInt32(record, 24));
        }
    }

    private static int Compare(ItemRecord left, ItemRecord right) {
        int result = left.FolderNid.CompareTo(right.FolderNid);
        if (result != 0) return result;
        result = left.Associated.CompareTo(right.Associated);
        return result != 0 ? result : left.Nid.CompareTo(right.Nid);
    }

    private static void WriteRecord(BinaryWriter writer, ItemRecord record) {
        writer.Write(record.FolderNid);
        writer.Write(record.Nid);
        writer.Write(record.Flags);
        writer.Write(record.PayloadOffset);
        writer.Write(record.PayloadLength);
    }

    private static ItemRecord ReadRecord(BinaryReader reader) => new ItemRecord(reader.ReadUInt32(),
        reader.ReadUInt32(), reader.ReadUInt32(), reader.ReadInt64(), reader.ReadInt32());

    private static void WriteProperty(BinaryWriter writer, MapiProperty property) {
        writer.Write(property.PropertyId);
        writer.Write((ushort)property.PropertyType);
        writer.Write(property.Flags);
        byte[] value;
        if (PstPropertyValueWriter.IsInline(property.PropertyType)) {
            value = BitConverter.GetBytes(PstPropertyValueWriter.EncodeInline(property));
        } else {
            value = PstPropertyValueWriter.EncodeVariable(property, 65001);
        }
        writer.Write(value.Length);
        writer.Write(value);
    }

    private static MapiProperty ReadProperty(BinaryReader reader) {
        ushort id = reader.ReadUInt16();
        var type = (MapiPropertyType)reader.ReadUInt16();
        uint flags = reader.ReadUInt32();
        int length = reader.ReadInt32();
        if (length < 0 || length > 64 * 1024 * 1024) {
            throw new InvalidDataException("A spooled PST table value has an invalid length.");
        }
        byte[] value = reader.ReadBytes(length);
        if (value.Length != length) throw new EndOfStreamException("A spooled PST table value is truncated.");
        if (!PstPropertyValueWriter.IsInline(type)) {
            return new MapiProperty(id, type, null, flags) { RawData = value };
        }
        if (value.Length != 4) throw new InvalidDataException("A spooled inline MAPI value is invalid.");
        uint inline = BitConverter.ToUInt32(value, 0);
        object? decoded;
        switch (type) {
            case MapiPropertyType.Null: decoded = null; break;
            case MapiPropertyType.Integer16: decoded = unchecked((short)inline); break;
            case MapiPropertyType.Integer32:
            case MapiPropertyType.ErrorCode: decoded = unchecked((int)inline); break;
            case MapiPropertyType.Floating32: decoded = BitConverter.ToSingle(value, 0); break;
            case MapiPropertyType.Boolean: decoded = inline != 0; break;
            default: decoded = unchecked((int)inline); break;
        }
        return new MapiProperty(id, type, decoded, flags);
    }

    private static PstWriterTableRow ReadRow(BinaryReader reader, ItemRecord record) {
        reader.BaseStream.Position = record.PayloadOffset;
        int count = reader.ReadInt32();
        if (count < 0 || count > 512) throw new InvalidDataException("A spooled PST table row has an invalid property count.");
        var properties = new MapiProperty[count];
        for (int index = 0; index < count; index++) properties[index] = ReadProperty(reader);
        if (reader.BaseStream.Position != record.PayloadOffset + record.PayloadLength) {
            throw new InvalidDataException("A spooled PST table row does not match its recorded length.");
        }
        return new PstWriterTableRow(record.Nid, properties);
    }

    private static bool IsUnread(IEnumerable<MapiProperty> properties) {
        int? flags = properties.GetNullableMapiValue(MapiKnownProperties.PidTag.MessageFlags);
        return !flags.HasValue || (flags.Value & 1) == 0;
    }

    public void Dispose() {
        // Disposing the payload writer would only flush rows that are no longer needed.
        _index.Dispose();
        _payload.Dispose();
    }

    internal sealed class PstWriterItemSortedReader : IDisposable {
        private readonly IEnumerator<ItemRecord> _records;
        private readonly BinaryReader _payload;
        private bool _hasCurrent;
        private uint _lastFolder;
        private bool _lastAssociated;
        private bool _hasRequest;

        internal PstWriterItemSortedReader(IEnumerable<ItemRecord> sortedRecords, Stream payload) {
            _payload = new BinaryReader(payload, Encoding.UTF8, leaveOpen: true);
            _records = sortedRecords.GetEnumerator();
            _hasCurrent = _records.MoveNext();
        }

        internal IEnumerable<PstWriterTableRow> ReadRows(uint folderNid, bool associated) {
            if (_hasRequest && (folderNid < _lastFolder ||
                (folderNid == _lastFolder && associated.CompareTo(_lastAssociated) <= 0))) {
                throw new InvalidOperationException("PST item spool groups must be requested in ascending order.");
            }
            _hasRequest = true;
            _lastFolder = folderNid;
            _lastAssociated = associated;
            while (_hasCurrent && _records.Current.FolderNid == folderNid &&
                _records.Current.Associated == associated) {
                yield return ReadRow(_payload, _records.Current);
                _hasCurrent = _records.MoveNext();
            }
        }

        internal bool IsExhausted => !_hasCurrent;

        public void Dispose() {
            _records.Dispose();
            _payload.Dispose();
        }
    }

    internal readonly struct ItemRecord {
        internal ItemRecord(uint folderNid, uint nid, uint flags,
            long payloadOffset, int payloadLength) {
            FolderNid = folderNid;
            Nid = nid;
            Flags = flags;
            PayloadOffset = payloadOffset;
            PayloadLength = payloadLength;
        }
        internal uint FolderNid { get; }
        internal uint Nid { get; }
        internal uint Flags { get; }
        internal bool Associated => (Flags & 1) != 0;
        internal long PayloadOffset { get; }
        internal int PayloadLength { get; }
    }
}
