namespace OfficeIMO.Email.Store;

/// <summary>Reads named values of one note as text, dates and lists.</summary>
internal sealed class NsfFields {
    private const int Rfc822HeaderLength = 14;
    private const int Rfc822KindMask = 7;
    private const int Rfc822Date = 1;
    private const int Rfc822List = 0x10;
    // The four kinds of recipients have two lists each, and one list holds at most 65,535 values.
    private const int MaximumListValues = 8 * ushort.MaxValue;

    private readonly NsfNote _note;
    private readonly long _maximumDecodedBytes;
    private readonly CancellationToken _cancellationToken;
    private bool _hasUnknownCharacters;
    private int _listValues;

    internal NsfFields(NsfNote note, long maximumDecodedBytes, CancellationToken cancellationToken) {
        _note = note;
        _maximumDecodedBytes = maximumDecodedBytes;
        _cancellationToken = cancellationToken;
    }

    /// <summary>True when a text value had a character without a known mapping.</summary>
    internal bool HasUnknownCharacters => _hasUnknownCharacters;

    /// <summary>True when a stored value was incomplete, so a part of it is missing.</summary>
    internal bool HasDamagedValues { get; private set; }

    /// <summary>Names of the fields that were left out because they are over the limit, or null when such a field stops the read.</summary>
    internal SortedSet<string>? OverLimitFields { get; private set; }

    /// <summary>Leaves out fields that are over the limit from now on, instead of stopping at the first one.</summary>
    internal void SkipOverLimit() => OverLimitFields ??= new SortedSet<string>(StringComparer.OrdinalIgnoreCase);

    internal void ReportDamagedValue() => HasDamagedValues = true;

    internal IEnumerable<NsfNote.NsfItemEntry> Named(string name) {
        foreach (NsfNote.NsfItemEntry item in _note.Items) if (item.Is(name)) yield return item;
    }

    internal bool Has(string name) => Named(name).Any();

    internal NsfValue Read(NsfNote.NsfItemEntry item) => _note.ReadValue(item, _maximumDecodedBytes, _cancellationToken);

    /// <summary>Reads a value, or notes that it is damaged or over the limit.</summary>
    internal bool TryRead(NsfNote.NsfItemEntry item, out NsfValue value) {
        try {
            value = Read(item);
            return true;
        } catch (InvalidDataException) {
            ReportDamagedValue();
            value = default;
            return false;
        } catch (OfficeLimitExceededException) when (OverLimitFields != null) {
            OverLimitFields.Add(item.Name);
            value = default;
            return false;
        }
    }

    /// <summary>True when a value holds an internet header field. Reports a value whose type cannot be read as damaged.</summary>
    internal bool IsHeader(NsfNote.NsfItemEntry item) {
        try {
            return _note.ReadType(item, _cancellationToken) == NsfItemType.Rfc822Text;
        } catch (InvalidDataException) {
            ReportDamagedValue();
            return false;
        }
    }

    /// <summary>First non-empty text of a field.</summary>
    internal string? Text(string name) {
        string? value = Texts(name).FirstOrDefault(text => !string.IsNullOrWhiteSpace(text));
        return value?.Trim();
    }

    internal List<string> Texts(string name) => Texts(Named(name), skipDamaged: true);

    internal List<string> Texts(IEnumerable<NsfNote.NsfItemEntry> items, bool skipDamaged = false) {
        var result = new List<string>();
        foreach (NsfNote.NsfItemEntry item in items) {
            if (item.IsEncrypted || item.IsPlaceholder) continue;
            NsfValue value;
            if (!skipDamaged) value = Read(item);
            else if (!TryRead(item, out value)) continue;
            byte[] bytes = value.Bytes;
            switch (value.Type) {
                case NsfItemType.Text:
                    result.Add(NsfText.Decode(bytes, value.Start, value.Length, ref _hasUnknownCharacters));
                    break;
                case NsfItemType.TextList:
                    AddList(bytes, value.Start, value.Length, result);
                    break;
                case NsfItemType.Rfc822Text:
                    if (!TryReadHeader(value, out NsfHeaderField field)) {
                        ReportDamagedValue();
                        break;
                    }
                    if (field.Kind == Rfc822Date) break;
                    if (field.IsList) AddList(bytes, field.ValueOffset, field.ValueLength, result);
                    else result.Add(NsfText.Decode(bytes, field.ValueOffset, field.ValueLength, ref _hasUnknownCharacters));
                    break;
            }
        }
        return result;
    }

    internal DateTimeOffset? Time(string name) {
        foreach (NsfNote.NsfItemEntry item in Named(name)) {
            if (item.IsEncrypted || item.IsPlaceholder || !TryRead(item, out NsfValue value)) continue;
            int start = value.Start;
            int length = value.Length;
            if (value.Type == NsfItemType.Rfc822Text) {
                if (!TryReadHeader(value, out NsfHeaderField field)) ReportDamagedValue();
                if (field.Kind != Rfc822Date) continue;
                start = field.ValueOffset;
                length = field.ValueLength;
            } else if (value.Type != NsfItemType.Time) {
                continue;
            }
            if (length == 0) continue;
            bool isDamaged = length < 8;
            DateTimeOffset? time = isDamaged ? null : NsfText.DecodeTime(value.Bytes, start, out isDamaged);
            if (!isDamaged) return time;
            ReportDamagedValue();
        }
        return null;
    }

    /// <summary>Splits an internet header field into its Notes value and its original text.</summary>
    internal static bool TryReadHeader(NsfValue value, out NsfHeaderField field) {
        field = default;
        if (value.Type != NsfItemType.Rfc822Text || value.Length < Rfc822HeaderLength) return false;
        byte[] bytes = value.Bytes;
        int start = value.Start;
        int headerLength = NsfSource.UInt16(bytes, start);
        uint flags = NsfSource.UInt32(bytes, start + 2);
        int valueLength = NsfSource.UInt16(bytes, start + 6);
        int originalLength = NsfSource.UInt16(bytes, start + 8) + NsfSource.UInt16(bytes, start + 10) + NsfSource.UInt16(bytes, start + 12);
        if (headerLength < Rfc822HeaderLength || (long)headerLength + valueLength + originalLength > value.Length) return false;
        field = new NsfHeaderField((int)(flags & Rfc822KindMask), (flags & Rfc822List) != 0,
            start + headerLength, valueLength, originalLength);
        return true;
    }

    private void AddList(byte[] bytes, int start, int length, List<string> result) {
        if (length == 0) return;
        int count = length < 2 ? 0 : NsfSource.UInt16(bytes, start);
        long offset = start + 2L + 2L * count;
        int end = start + length;
        if (offset > end) {
            ReportDamagedValue();
            return;
        }
        if ((_listValues += count) > MaximumListValues) throw NsfSource.Invalid("A message has too many list values.");
        for (int index = 0; index < count; index++) {
            int size = NsfSource.UInt16(bytes, start + 2 + 2 * index);
            if (offset + size > end) {
                ReportDamagedValue();
                return;
            }
            result.Add(NsfText.Decode(bytes, (int)offset, size, ref _hasUnknownCharacters));
            offset += size;
        }
    }
}

/// <summary>Positions of the parts of a stored internet header field.</summary>
internal readonly struct NsfHeaderField {
    internal NsfHeaderField(int kind, bool isList, int valueOffset, int valueLength, int originalLength) {
        Kind = kind;
        IsList = isList;
        ValueOffset = valueOffset;
        ValueLength = valueLength;
        OriginalLength = originalLength;
    }
    internal int Kind { get; }
    internal bool IsList { get; }
    internal int ValueOffset { get; }
    internal int ValueLength { get; }
    /// <summary>Position of the header line as it was received: name, delimiter and text.</summary>
    internal int OriginalOffset => ValueOffset + ValueLength;
    internal int OriginalLength { get; }
}
