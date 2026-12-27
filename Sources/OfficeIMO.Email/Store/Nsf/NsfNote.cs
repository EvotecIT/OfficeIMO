namespace OfficeIMO.Email.Store;

/// <summary>Value types of note items used for messages and other items.</summary>
internal static class NsfItemType {
    internal const int Unknown = 0;
    internal const int Composite = 0x0001;
    internal const int Object = 0x0003;
    internal const int MimePart = 0x0019;
    internal const int Number = 0x0300;
    internal const int NumberList = 0x0301;
    internal const int Time = 0x0400;
    internal const int TimeList = 0x0401;
    internal const int Text = 0x0500;
    internal const int TextList = 0x0501;
    internal const int Rfc822Text = 0x0502;
}

/// <summary>Header and item table of one note.</summary>
internal sealed class NsfNote {
    private const int HeaderLength = 100;
    private const int ItemEntryLength = 8;
    private const int ResponseEntryLength = 4;
    private const int NonSummaryHeaderLength = 68;
    private const int StatusDeleted = 0x0001;
    private const int StatusTruncated = 0x0010;
    private const int StatusHidden = 0x0040;
    private const int StatusInTrash = 0x8000;
    private const int DocumentClass = 0x0001;
    private const int ViewClass = 0x0008;
    private const int FlagSummary = 0x0004;
    private const int FlagTypeImplied = 0x0008;
    private const int FlagEncrypted = 0x0010;
    private const int FlagPlaceholder = 0x0100;
    private const int FlagCompressed = 0x8000;
    private const int MaximumArrayLength = 0x7FFFFFC7;

    private readonly NsfDatabase _database;
    private readonly NsfRecord _record;
    private readonly byte[] _header;
    private readonly uint _length;
    private List<NsfItemEntry>? _items;
    private byte[]? _nonSummary;
    private NsfRecord? _nonSummaryRecord;
    private long _nonSummaryStart;
    private string? _nonSummaryFailure;
    private bool _readsValuesAlone;
    private bool _isNonSummaryInline;
    private readonly HashSet<int> _decodedItems = new HashSet<int>();
    private NsfNote? _limitOwner;
    private long _decodedBytes;
    private long _decodedBodyBytes;
    private long _loadedBytes;

    private NsfNote(NsfDatabase database, NsfRecord record, uint identifier, byte[] header, uint length) {
        _database = database;
        _record = record;
        _header = header;
        _length = length;
        Identifier = identifier;
    }

    internal uint Identifier { get; }

    /// <summary>Identity that the note keeps in every copy of the database, as Notes shows it. A note without one gets its identifier.</summary>
    internal string UniversalId {
        get {
            uint[] parts = { EmailBinary.ReadUInt32(_header, 14), EmailBinary.ReadUInt32(_header, 10), EmailBinary.ReadUInt32(_header, 22), EmailBinary.ReadUInt32(_header, 18) };
            return parts.All(part => part == 0) ? Identifier.ToString("X8", CultureInfo.InvariantCulture)
                : string.Concat(parts.Select(part => part.ToString("X8", CultureInfo.InvariantCulture)));
        }
    }

    internal bool IsDocument => (EmailBinary.ReadUInt16(_header, 40) & DocumentClass) != 0;
    /// <summary>True for the design note of a view or folder.</summary>
    internal bool IsView => !IsDocument && (EmailBinary.ReadUInt16(_header, 40) & ViewClass) != 0;
    internal bool IsDeleted => (Status & (StatusDeleted | StatusInTrash)) != 0;
    internal bool IsInTrash => (Status & StatusInTrash) != 0;
    internal bool IsHidden => (Status & StatusHidden) != 0;
    internal bool IsTruncated => (Status & StatusTruncated) != 0;
    internal IReadOnlyList<NsfItemEntry> Items => _items ?? throw new InvalidOperationException("The item table is not loaded.");
    private int Status => EmailBinary.ReadUInt16(_header, 38);

    internal DateTimeOffset? ReadModified(out bool isDamaged) => NsfText.DecodeTime(_header, 42, out isDamaged);

    /// <summary>Opens a note. Objects, deletion stubs and unused identifiers return null.</summary>
    internal static NsfNote? Open(NsfDatabase database, uint identifier, CancellationToken cancellationToken) {
        NsfRecord? record = database.OpenRecord(identifier, cancellationToken);
        if (record == null) return null;
        byte[] start = record.Read(0, 10, cancellationToken);
        if (record.IsInFile && (start[0] == 0x07 || start[0] == 0x1B) && start[1] == 0) return null;
        uint length = EmailBinary.ReadUInt32(start, 2);
        if (start[0] != 4 || start[1] != 0 || length > record.Length || EmailBinary.ReadUInt32(start, 6) != identifier)
            throw NsfSource.Invalid("A note record does not match its index entry.");
        return length < HeaderLength ? null
            : new NsfNote(database, record, identifier, record.Read(0, HeaderLength, cancellationToken), length);
    }

    /// <summary>Reads the item table and checks that it accounts for the stored sizes.</summary>
    internal void LoadItems(CancellationToken cancellationToken) {
        if (_items != null) return;
        int count = EmailBinary.ReadUInt16(_header, 50);
        long tableEnd = HeaderLength + (long)count * ItemEntryLength;
        if (tableEnd > _length) throw NsfSource.Invalid("A note ends inside its item table.");
        byte[] table = _record.Read(HeaderLength, count * ItemEntryLength, cancellationToken);
        var items = new List<NsfItemEntry>(count);
        long summaryOffset = tableEnd;
        long nonSummaryOffset = 0;
        for (int index = 0; index < count; index++) {
            int entry = index * ItemEntryLength;
            int field = EmailBinary.ReadUInt16(table, entry);
            if (field >= _database.Fields.Count) throw NsfSource.Invalid("A note uses an unknown field.");
            int flags = EmailBinary.ReadUInt16(table, entry + 2);
            int length = EmailBinary.ReadUInt16(table, entry + 4);
            bool isSummary = (flags & FlagSummary) != 0;
            items.Add(new NsfItemEntry(index, _database.Fields[field], flags, length, isSummary ? summaryOffset : nonSummaryOffset));
            if (isSummary) summaryOffset += length;
            else nonSummaryOffset += length;
        }
        summaryOffset += (long)EmailBinary.ReadUInt16(_header, 54) * ResponseEntryLength;
        uint location = EmailBinary.ReadUInt32(_header, 56);
        uint declared = EmailBinary.ReadUInt32(_header, 60);
        // The location is an offset in the note or the page of a separate object. A small page number can look like
        // an offset, so the declared size decides: only a separate object counts its own header. Some objects have unused
        // space for a second header behind the values.
        bool inline = nonSummaryOffset > 0 && declared == nonSummaryOffset;
        if (summaryOffset > _length ||
            nonSummaryOffset > 0 && !inline && declared != nonSummaryOffset + NonSummaryHeaderLength &&
                declared != nonSummaryOffset + 2 * NonSummaryHeaderLength ||
            inline && (location < summaryOffset || location > _length || nonSummaryOffset > _length - location))
            throw NsfSource.Invalid("The item sizes of a note do not match its record.");
        NonSummaryLength = nonSummaryOffset;
        _isNonSummaryInline = inline;
        _items = items;
    }

    /// <summary>Total size of the values stored apart from the note's fields.</summary>
    internal long NonSummaryLength { get; private set; }

    /// <summary>Name of the body when the limit applies to it and to the other values separately.</summary>
    internal string? SeparateBody { get; set; }

    /// <summary>Counts the values of this note towards the limit of another one, with which it makes one item.</summary>
    internal void ShareLimit(NsfNote owner) => _limitOwner = owner;

    /// <summary>Reads only the type of a value, which does not count towards the limit of decoded bytes.</summary>
    internal int ReadType(NsfItemEntry item, CancellationToken cancellationToken) {
        if ((item.Flags & FlagTypeImplied) != 0 || item.Length < 2) return item.Field.Type;
        byte[] type = item.IsSummary ? _record.Read(item.Offset, 2, cancellationToken) : ReadNonSummary(item.Offset, 2, 0, cancellationToken);
        return EmailBinary.ReadUInt16(type, 0);
    }

    /// <summary>Reads one value.</summary>
    /// <param name="item">Entry of this note.</param>
    /// <param name="maximumDecodedBytes">Most bytes all values read from this note may have together.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    internal NsfValue ReadValue(NsfItemEntry item, long maximumDecodedBytes, CancellationToken cancellationToken) {
        bool isCompressed = (item.Flags & FlagCompressed) != 0 && !item.IsEncrypted;
        if (!isCompressed) CountDecoded(item, item.Length, maximumDecodedBytes);
        byte[] bytes;
        if (item.IsSummary) {
            bytes = _record.Read(item.Offset, item.Length, cancellationToken);
        } else {
            bytes = ReadNonSummary(item.Offset, item.Length, maximumDecodedBytes, cancellationToken);
        }
        int type = item.Field.Type;
        int start = 0;
        if ((item.Flags & FlagTypeImplied) == 0 && bytes.Length >= 2) {
            type = EmailBinary.ReadUInt16(bytes, 0);
            start = 2;
        }
        if (isCompressed) {
            if (bytes.Length - start < 4) throw NsfSource.Invalid("A compressed value is truncated.");
            // The declared size counts the type word as well.
            long size = EmailBinary.ReadUInt32(bytes, start) - (long)start;
            if (size < 0) throw NsfSource.Invalid("A compressed value has an invalid size.");
            CountDecoded(item, size, maximumDecodedBytes);
            bytes = NsfCompression.DecodeCx(bytes, start + 4, bytes.Length - start - 4, (int)Math.Min(size, int.MaxValue));
            start = 0;
        }
        return new NsfValue(type, bytes, start);
    }

    // Values are read again when a field is needed twice. Only the first time counts.
    private void CountDecoded(NsfItemEntry item, long length, long maximumDecodedBytes) {
        if (_decodedItems.Contains(item.Index)) return;
        ref long total = ref SeparateBody != null && item.Is(SeparateBody) ? ref (_limitOwner ?? this)._decodedBodyBytes : ref (_limitOwner ?? this)._decodedBytes;
        if (length > maximumDecodedBytes - total) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes),
                total + length, maximumDecodedBytes);
        }
        _decodedItems.Add(item.Index);
        total += length;
    }

    // All values are read together once. When they are larger than the limit, or their end is missing, each value is read
    // alone, so that a large or damaged body does not hide a small field next to it.
    private byte[] ReadNonSummary(long offset, int length, long maximumDecodedBytes, CancellationToken cancellationToken) {
        if (_nonSummaryFailure != null) throw new InvalidDataException(_nonSummaryFailure);
        if (_nonSummaryRecord == null) {
            try {
                _nonSummaryRecord = OpenNonSummary(cancellationToken);
            } catch (InvalidDataException exception) {
                _nonSummaryFailure = exception.Message;
                throw;
            }
        }
        // Notes of one entry are in memory together, so what they load at once shares a limit too.
        ref long loaded = ref (_limitOwner ?? this)._loadedBytes;
        if (_nonSummary == null && !_readsValuesAlone && NonSummaryLength <= Math.Min(maximumDecodedBytes, MaximumArrayLength) - loaded) {
            try {
                loaded += NonSummaryLength;
                _nonSummary = _nonSummaryRecord.Read(_nonSummaryStart, (int)NonSummaryLength, cancellationToken);
            } catch (InvalidDataException) {
                _readsValuesAlone = true;
            }
        }
        if (_nonSummary == null) return _nonSummaryRecord.Read(_nonSummaryStart + offset, length, cancellationToken);
        var bytes = new byte[length];
        Buffer.BlockCopy(_nonSummary, (int)offset, bytes, 0, length);
        return bytes;
    }

    private NsfRecord OpenNonSummary(CancellationToken cancellationToken) {
        uint location = EmailBinary.ReadUInt32(_header, 56);
        if (_isNonSummaryInline) {
            _nonSummaryStart = location;
            return _record;
        }
        NsfRecord record = _database.OpenNonSummary(location, cancellationToken);
        byte[] header = record.Read(0, NonSummaryHeaderLength, cancellationToken);
        if (header[0] != 0x10 || header[1] != 0 || EmailBinary.ReadUInt32(header, 6) != Identifier ||
            EmailBinary.ReadUInt32(header, 2) != EmailBinary.ReadUInt32(_header, 60))
            throw NsfSource.Invalid("The message content does not match its note.");
        _nonSummaryStart = NonSummaryHeaderLength;
        return record;
    }

    /// <summary>One entry of the item table.</summary>
    internal readonly struct NsfItemEntry {
        internal NsfItemEntry(int index, NsfFieldName field, int flags, int length, long offset) {
            Index = index;
            Field = field;
            Flags = flags;
            Length = length;
            Offset = offset;
        }
        internal int Index { get; }
        internal NsfFieldName Field { get; }
        internal string Name => Field.Name;
        internal int Flags { get; }
        internal int Length { get; }
        internal long Offset { get; }
        internal bool IsSummary => (Flags & FlagSummary) != 0;
        internal bool IsEncrypted => (Flags & FlagEncrypted) != 0;
        internal bool IsPlaceholder => (Flags & FlagPlaceholder) != 0;
        /// <summary>True when the value has more than its type.</summary>
        internal bool HasContent => Length > ((Flags & FlagTypeImplied) != 0 ? 0 : 2);
        internal bool Is(string name) => string.Equals(Name, name, StringComparison.OrdinalIgnoreCase);
    }
}

/// <summary>One decoded item value without its type word.</summary>
internal readonly struct NsfValue {
    internal NsfValue(int type, byte[] bytes, int start) {
        Type = type;
        Bytes = bytes;
        Start = start;
    }
    internal int Type { get; }
    internal byte[] Bytes { get; }
    internal int Start { get; }
    internal int Length => Bytes.Length - Start;
}
