namespace OfficeIMO.Email.Store;

/// <summary>Reads named values of one note as text, dates and lists.</summary>
internal sealed class NsfFields {
    private const int ListHeaderLength = 4;
    private const int Rfc822HeaderLength = 14;
    private const int Rfc822KindMask = 7;
    private const int Rfc822Date = 1;
    private const int Rfc822List = 0x10;
    // The four kinds of recipients have two lists each, and one list holds at most 65,535 values.
    private const int MaximumListValues = 8 * ushort.MaxValue;

    private readonly NsfNote _note;
    private readonly long _maximumDecodedBytes;
    private readonly CancellationToken _cancellationToken;
    // A long list is read once, because every changed occurrence of an entry needs it again.
    private readonly Dictionary<string, List<string>> _textLists = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, List<NsfTime>> _timeLists = new Dictionary<string, List<NsfTime>>(StringComparer.OrdinalIgnoreCase);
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

    /// <summary>Names of the fields that were asked for and are encrypted, or have no value in this database.</summary>
    internal SortedSet<string>? UnavailableFields { get; private set; }

    /// <summary>Leaves out fields that are over the limit from now on, instead of stopping at the first one.</summary>
    internal void SkipOverLimit() => OverLimitFields ??= new SortedSet<string>(StringComparer.OrdinalIgnoreCase);

    internal void ReportDamagedValue() => HasDamagedValues = true;

    /// <summary>Receives the name of every field that is asked for. A test uses it to find fields it does not cover.</summary>
    internal ISet<string>? RequestedNames { get; set; }

    internal IEnumerable<NsfNote.NsfItemEntry> Named(string name) {
        RequestedNames?.Add(name);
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

    /// <summary>Reads all texts of a field. The list belongs to this object and must not be changed.</summary>
    internal List<string> Texts(string name) {
        if (_textLists.TryGetValue(name, out List<string>? known)) return known;
        List<string> result = Texts(Named(name), skipDamaged: true);
        if (result.Count > 1) _textLists.Add(name, result);
        return result;
    }

    private bool IsUnavailable(NsfNote.NsfItemEntry item) {
        if (!item.IsEncrypted && !item.IsPlaceholder) return false;
        (UnavailableFields ??= new SortedSet<string>(StringComparer.OrdinalIgnoreCase)).Add(item.Name);
        return true;
    }

    internal List<string> Texts(IEnumerable<NsfNote.NsfItemEntry> items, bool skipDamaged = false) {
        var result = new List<string>();
        foreach (NsfNote.NsfItemEntry item in items) {
            if (IsUnavailable(item)) continue;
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
            if (IsUnavailable(item) || !TryRead(item, out NsfValue value)) continue;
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

    /// <summary>Reads all dates of a field. A value without a date is left out. The list must not be changed.</summary>
    internal List<NsfTime> Times(string name) {
        if (_timeLists.TryGetValue(name, out List<NsfTime>? known)) return known;
        var result = new List<NsfTime>();
        foreach (NsfNote.NsfItemEntry item in Named(name)) {
            if (IsUnavailable(item) || !TryRead(item, out NsfValue value) || value.Length == 0) continue;
            if (value.Type == NsfItemType.Time) AddTimes(value.Bytes, value.Start, value.Length, 1, result);
            else if (value.Type == NsfItemType.TimeList && ReadListLength(value, 8) is { } count)
                AddTimes(value.Bytes, value.Start + ListHeaderLength, value.Length - ListHeaderLength, count, result);
        }
        if (result.Count > 1) _timeLists.Add(name, result);
        return result;
    }

    private void AddTimes(byte[] bytes, int start, int length, int count, List<NsfTime> result) {
        if (length < 8L * count) {
            ReportDamagedValue();
            return;
        }
        for (int index = 0; index < count; index++) {
            NsfTime? time = NsfTime.Read(bytes, start + 8 * index, out bool isDamaged);
            // Outlook has no other years, and calculating with dates near the last one could go past it.
            if (isDamaged || time?.Utc.Year is < 1601 or > 4500) ReportDamagedValue();
            else if (time != null) result.Add(time.Value);
        }
    }

    /// <summary>First whole number of a field. The mail design stores some numbers as text.</summary>
    internal int? Integer(string name) {
        foreach (NsfNote.NsfItemEntry item in Named(name)) {
            if (IsUnavailable(item) || !TryRead(item, out NsfValue value) || value.Length == 0) continue;
            int start = value.Start;
            if (value.Type == NsfItemType.NumberList) {
                if (ReadListLength(value, 8) is not > 0) continue;
                start += ListHeaderLength;
            } else if (value.Type != NsfItemType.Number) {
                return int.TryParse(Text(name), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int parsed) ? parsed : null;
            }
            if (value.Bytes.Length - start < 8) {
                ReportDamagedValue();
                continue;
            }
            double number = BitConverter.Int64BitsToDouble((long)((ulong)EmailBinary.ReadUInt32(value.Bytes, start + 4) << 32 | EmailBinary.ReadUInt32(value.Bytes, start)));
            return number >= int.MinValue && number <= int.MaxValue ? (int)number : null;
        }
        return null;
    }

    /// <summary>
    /// Reads how many single values a list of numbers or dates has. The mail design does not store the ranges that can follow
    /// them, so a list with ranges is reported.
    /// </summary>
    private int? ReadListLength(NsfValue value, int size) {
        int count = value.Length < ListHeaderLength ? 0 : EmailBinary.ReadUInt16(value.Bytes, value.Start);
        if (value.Length < ListHeaderLength + (long)size * count || EmailBinary.ReadUInt16(value.Bytes, value.Start + 2) != 0) {
            ReportDamagedValue();
            return null;
        }
        if ((_listValues += count) > MaximumListValues) throw NsfSource.Invalid("A message has too many list values.");
        return count;
    }

    /// <summary>Splits an internet header field into its Notes value and its original text.</summary>
    internal static bool TryReadHeader(NsfValue value, out NsfHeaderField field) {
        field = default;
        if (value.Type != NsfItemType.Rfc822Text || value.Length < Rfc822HeaderLength) return false;
        byte[] bytes = value.Bytes;
        int start = value.Start;
        int headerLength = EmailBinary.ReadUInt16(bytes, start);
        uint flags = EmailBinary.ReadUInt32(bytes, start + 2);
        int valueLength = EmailBinary.ReadUInt16(bytes, start + 6);
        int originalLength = EmailBinary.ReadUInt16(bytes, start + 8) + EmailBinary.ReadUInt16(bytes, start + 10) + EmailBinary.ReadUInt16(bytes, start + 12);
        if (headerLength < Rfc822HeaderLength || (long)headerLength + valueLength + originalLength > value.Length) return false;
        field = new NsfHeaderField((int)(flags & Rfc822KindMask), (flags & Rfc822List) != 0,
            start + headerLength, valueLength, originalLength);
        return true;
    }

    private void AddList(byte[] bytes, int start, int length, List<string> result) {
        if (length == 0) return;
        int count = length < 2 ? 0 : EmailBinary.ReadUInt16(bytes, start);
        long offset = start + 2L + 2L * count;
        int end = start + length;
        if (offset > end) {
            ReportDamagedValue();
            return;
        }
        if ((_listValues += count) > MaximumListValues) throw NsfSource.Invalid("A message has too many list values.");
        for (int index = 0; index < count; index++) {
            int size = EmailBinary.ReadUInt16(bytes, start + 2 + 2 * index);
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
