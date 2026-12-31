namespace OfficeIMO.Pdf;

internal sealed class ToUnicodeCMap {
    private const int MaxMappings = 65536;
    // A longer range is only kept when its codes fit the table of two-byte codes, which bounds its size, and the codes of
    // all such ranges are counted, which bounds the work.
    private const int MaxRangeMappings = 4096;
    private const int MaxLongRangeCodes = 4 * 65536;
    private const int MaxSourceCodeBytes = 4;
    private const int MaxDestinationTextCharacters = 4096;
    private const int MaxReverseMappingTextCharacters = 64;
    private const int MaxReservedMappings = 512;
    private const int MaxReverseMapNodes = 65536;
    private const int MinTabledRangeMappings = 64;
    private const int MaxDestinationHexCharactersWithWhitespace = MaxDestinationTextCharacters * 8;

    // Text is decoded one glyph at a time, so lookups dominate. One- and two-byte codes, the common
    // case, live in tables with bounded lookups: a direct array and an integer-keyed dictionary
    // whose 65,536 possible keys cannot be made to share a hash bucket chain beyond its prime modulus.
    private string?[]? _oneByteMap;
    private Dictionary<int, string>? _twoByteMap;
    // Fonts often map all 65,536 codes in ranges of 256. Ranges keep one character per code instead of a string.
    private TwoByteUnits? _twoByteUnits;
    // Longer codes are keyed by source-code byte count and value. A balanced tree bounds lookup cost
    // for untrusted codes, including colliding integer hashes.
    private SortedDictionary<ulong, string>? _longMap;
    private int _twoByteCapacity;
    private int _oneByteCount;
    private int _maxKeyBytes = 1;
    private int _processedMappings;
    private int _longRangeCodes;
    private long _retainedMappingTextCharacters;

    // Only editing needs codes for text, so reading a document just notes the mappings that can answer it, in file
    // order. The first code declared for a text wins and stays usable when its code is mapped again later.
    private readonly List<ReversibleMapping> _reversibleMappings = new();
    private long _retainedReverseTextCharacters;
    private long _retainedReverseCodeCharacters;
    private ReverseMapNode? _reverseMapRoot;
    private TwoByteUnits? _reverseUnits;
    private bool[]? _reversePages;
    private int _reversePageCount;
    private int _reverseMapNodeCount = 1;
    private bool _reverseMapBudgetExhausted;

    /// <summary>True when mappings were left out because they exceed what one map may hold or take to read.</summary>
    internal bool IsIncomplete { get; private set; }

    internal int MappingCount => _oneByteCount + TextMappingCount + (_twoByteUnits?.Count ?? 0);

    private int TextMappingCount => (_twoByteMap?.Count ?? 0) + (_longMap?.Count ?? 0);

    /// <summary>Conservative retained-size estimate used when admitting a font to the document cache.</summary>
    /// <remarks>Allowances cover mapping entries and strings, plus the reverse nodes, sparse child dictionaries
    /// and their capacity that looking up codes for text would add. Noted mappings can outlive replacement of a
    /// forward mapping.</remarks>
    internal long EstimatedRetainedBytes =>
        (_oneByteCount + TextMappingCount) * 128L + _retainedMappingTextCharacters * sizeof(char) +
        // Looking up codes for text adds a second table, with a page for every 256 characters that ranges reach.
        (_twoByteUnits?.RetainedBytes ?? 0L) + (_reversePageCount == 0 ? 0L : TwoByteUnits.GetRetainedBytes(_reversePageCount)) +
        Math.Min(_retainedReverseTextCharacters + 1L, MaxReverseMapNodes) * 256L + _reversibleMappings.Count * 32L +
        (_retainedReverseTextCharacters + _retainedReverseCodeCharacters) * sizeof(char);

    /// <summary>Source code hex strings and their mapped text.</summary>
    internal IEnumerable<KeyValuePair<string, string>> Mappings {
        get {
            for (int code = 0; code < (_oneByteMap?.Length ?? 0); code++) {
                if (_oneByteMap![code] is string text) yield return new KeyValuePair<string, string>(FormatKey(CreateKey(1, (uint)code)), text);
            }
            foreach (KeyValuePair<int, string> mapping in TwoByteMappings) {
                yield return new KeyValuePair<string, string>(FormatKey(CreateKey(2, (uint)mapping.Key)), mapping.Value);
            }
            if (_longMap == null) yield break;
            foreach (KeyValuePair<ulong, string> mapping in _longMap) {
                yield return new KeyValuePair<string, string>(FormatKey(mapping.Key), mapping.Value);
            }
        }
    }

    /// <summary>Two-byte source codes in ascending order with their mapped text.</summary>
    internal IEnumerable<KeyValuePair<int, string>> TwoByteMappings {
        get {
            if (_twoByteUnits == null) {
                return _twoByteMap == null ? Enumerable.Empty<KeyValuePair<int, string>>() : _twoByteMap.OrderBy(static mapping => mapping.Key);
            }
            return EnumerateTabled(_twoByteUnits, _twoByteMap);

            static IEnumerable<KeyValuePair<int, string>> EnumerateTabled(TwoByteUnits units, Dictionary<int, string>? texts) {
                for (int code = 0; code <= 0xFFFF; code++) {
                    if (units.TryGet(code, out char unit)) yield return new KeyValuePair<int, string>(code, CreateText(unit));
                    else if (texts != null && texts.TryGetValue(code, out string? text)) yield return new KeyValuePair<int, string>(code, text);
                }
            }
        }
    }

    public static bool TryParse(byte[] data, out ToUnicodeCMap? cmap) {
        try {
            string s = PdfCMapSyntax.RemoveCommentsAndStrings(PdfEncoding.Latin1GetString(data));
            var inst = new ToUnicodeCMap();
            inst.Parse(s);
            cmap = inst; return true;
        } catch { cmap = null; return false; }
    }

    private void Parse(string s) {
        // Handle beginbfchar / endbfchar lines like: <AB> <00E9>
        int position = 0;
        while (TryFindSection(s, "beginbfchar", "endbfchar", ref position, out int bodyStart, out int bodyEnd)) {
            int entry = bodyStart;
            ReserveMappings(bodyEnd - bodyStart);
            while (TryMatchHexEntry(s, ref entry, bodyEnd, 2, out HexGroups groups) && CanAddMapping()) {
                AddMapSlice(s, groups.Start0, groups.End0, s, groups.Start1, groups.End1);
            }

            if (IsIncomplete && HasReachedMappingLimit()) {
                break;
            }
        }
        // Handle beginbfrange / endbfrange, sequential mapping
        position = 0;
        while (TryFindSection(s, "beginbfrange", "endbfrange", ref position, out int bodyStart, out int bodyEnd)) {
            if (IsIncomplete && HasReachedMappingLimit()) {
                break;
            }

            ReserveMappings(bodyEnd - bodyStart);
            if (s.IndexOf('[', bodyStart, bodyEnd - bodyStart) < 0) {
                AddSequentialRanges(s, bodyStart, bodyEnd);
                continue;
            }

            string body = s.Substring(bodyStart, bodyEnd - bodyStart);
            string sequentialBody = RemoveRangeArrayEntries(body);
            AddSequentialRanges(sequentialBody, 0, sequentialBody.Length);
            int entry = 0;
            while (TryMatchRangeArrayEntry(body, ref entry, out HexGroups groups, out int destinationsStart, out int destinationsEnd) && CanAddMapping()) {
                string fromHex = RemoveHexWhitespace(groups.Value(body, 0));
                uint from = Convert.ToUInt32(fromHex, 16);
                uint to = Convert.ToUInt32(RemoveHexWhitespace(groups.Value(body, 1)), 16);
                if (to < from) {
                    continue;
                }

                int rangeLength = (int)Math.Min((ulong)MaxMappings, (ulong)to - from + 1);
                int keyBytes = fromHex.Length / 2;
                int index = 0;
                foreach (string destination in ReadHexArrayEntries(body.Substring(destinationsStart, destinationsEnd - destinationsStart))) {
                    if (index >= rangeLength || !CanAddMapping()) {
                        break;
                    }

                    uint code = from + (uint)index;
                    string srcHex = code.ToString("X", System.Globalization.CultureInfo.InvariantCulture).PadLeft(keyBytes * 2, '0');
                    AddMap(srcHex, destination);
                    index++;
                }
            }
        }
    }

    private void AddSequentialRanges(string text, int entry, int end) {
        while (TryMatchHexEntry(text, ref entry, end, 3, out HexGroups groups) && CanAddMapping()) {
            uint from = ReadCode(text, groups.Start0, groups.End0, out int fromDigits);
            uint to = ReadCode(text, groups.Start1, groups.End1, out _);
            ulong rangeLength = to >= from ? (ulong)to - from + 1 : 0;
            if (rangeLength == 0) continue;
            bool isLong = rangeLength > MaxRangeMappings;
            if (isLong ? rangeLength > (ulong)(MaxLongRangeCodes - _longRangeCodes) : rangeLength > (ulong)(MaxMappings - _processedMappings)) {
                IsIncomplete = true;
                continue;
            }

            if (isLong) _longRangeCodes += (int)rangeLength;
            else _processedMappings += (int)rangeLength;
            int destinationDigits = CountHexDigits(text, groups.Start2, groups.End2);
            if (destinationDigits > MaxDestinationTextCharacters * 4) {
                IsIncomplete = true;
                continue;
            }

            // ISO 32000-1, 9.10.3: a bfrange destination advances by incrementing its last byte. A multi-character
            // destination such as <005b00310035005d> ("[15]") is wider than 32 bits, so only its final UTF-16 unit advances.
            uint first = 0;
            char[]? destination = null;
            if (destinationDigits <= 8) {
                TryReadCode(text, groups.Start2, groups.End2, out first, out _);
            } else {
                destination = ReadHexUnits(text, groups.Start2, groups.End2, destinationDigits);
                first = destination[destination.Length - 1];
            }

            if (destination == null && rangeLength >= MinTabledRangeMappings && fromDigits / 2 == 2 && to <= 0xFFFFU &&
                first + rangeLength - 1 <= 0xFFFFU) {
                if (isLong) SetUnmappedUnitRange((int)from, (char)first, (int)rangeLength);
                else SetUnitRange((int)from, (char)first, (int)rangeLength);
                continue;
            }
            if (isLong) {
                IsIncomplete = true;
                continue;
            }

            // Bound iterations by the validated count, including a range ending at FFFFFFFF.
            for (int index = 0; index < (int)rangeLength; index++) {
                uint code = from + (uint)index;
                int keyBytes = GetRangeKeyBytes(fromDigits, code);
                if (keyBytes > MaxSourceCodeBytes) continue;
                uint value = unchecked(first + (uint)index);
                string mapped;
                if (destination != null) {
                    destination[destination.Length - 1] = (char)(value & 0xFFFFU);
                    mapped = new string(destination);
                } else if (value <= 0xFFFFU) {
                    mapped = CreateText((char)value);
                } else {
                    mapped = new string(new[] { (char)(value >> 16), (char)(value & 0xFFFFU) });
                }
                SetMapping(keyBytes, code, mapped);
            }
        }
    }

    /// <summary>Reads a source code of a range. A code without digits or beyond 32 bits makes the whole CMap unreadable.</summary>
    private static uint ReadCode(string text, int start, int end, out int digits) {
        if (!TryReadCode(text, start, end, out uint code, out digits) || digits == 0) {
            throw new FormatException("A ToUnicode range code is not a 32-bit hexadecimal number.");
        }
        return code;
    }

    private static bool TryReadCode(string text, int start, int end, out uint code, out int digits) {
        code = 0;
        digits = 0;
        for (int index = start; index < end; index++) {
            if (IsHexPadding(text[index])) continue;
            if (code > 0x0FFFFFFFU) return false;
            code = (code << 4) | (uint)ReadHexDigit(text[index]);
            digits++;
        }
        return true;
    }

    /// <summary>Bytes of a code in a range: those of the declared start, or as many as the value needs.</summary>
    private static int GetRangeKeyBytes(int fromDigits, uint code) {
        int valueBytes = code > 0xFFFFFFU ? 4 : code > 0xFFFFU ? 3 : code > 0xFFU ? 2 : 1;
        return Math.Max(fromDigits / 2, valueBytes);
    }

    private static bool IsHexPadding(char value) => value == '\0' || char.IsWhiteSpace(value);

    /// <summary>Value of a hexadecimal digit, or -1 for any other character.</summary>
    private static int ReadHexDigit(char value) =>
        value is >= '0' and <= '9' ? value - '0'
            : value is >= 'A' and <= 'F' ? value - 'A' + 10
            : value is >= 'a' and <= 'f' ? value - 'a' + 10 : -1;

    private static int CountHexDigits(string text, int start, int end) {
        int digits = 0;
        for (int index = start; index < end; index++) {
            if (!IsHexPadding(text[index])) digits++;
        }
        return digits;
    }

    /// <summary>Reads mapped text, which may hold several code points, as UTF-16.</summary>
    private static string ReadText(string text, int start, int end, int digits) {
        if (digits is > 0 and <= 4) {
            int unit = 0;
            for (int index = start; index < end && unit >= 0; index++) {
                if (IsHexPadding(text[index])) continue;
                int digit = ReadHexDigit(text[index]);
                unit = digit < 0 ? -1 : (unit << 4) | digit;
            }
            if (unit >= 0) return CreateText((char)unit);
        }

        return new string(ReadHexUnits(text, start, end, digits));
    }

    /// <summary>Reads 16-bit big-endian units; a value that does not fill its first unit is padded on the left.</summary>
    private static char[] ReadHexUnits(string text, int start, int end, int digits) {
        if (digits == 0) return Array.Empty<char>();
        var units = new char[(digits + 3) / 4];
        int position = units.Length * 4 - digits;
        for (int index = start; index < end; index++) {
            if (IsHexPadding(text[index])) continue;
            int digit = ReadHexDigit(text[index]);
            // Destinations inside range arrays can hold any character.
            if (digit < 0) return ConvertUnits(RemoveHexWhitespace(text.Substring(start, end - start)));
            units[position >> 2] = (char)((units[position >> 2] << 4) | digit);
            position++;
        }
        return units;
    }

    // The number parser decides which malformed units still have a value; one without a value makes the CMap unreadable.
    private static char[] ConvertUnits(string hex) {
        hex = hex.PadLeft(((hex.Length + 3) / 4) * 4, '0');
        var units = new char[hex.Length / 4];
        for (int index = 0; index < units.Length; index++) units[index] = (char)Convert.ToUInt16(hex.Substring(index * 4, 4), 16);
        return units;
    }

    private static readonly string[] AsciiText = PdfEncoding.CreateSingleCharacterStrings(
        Enumerable.Range(0, 128).Select(static value => (char)value).ToArray());

    private static string CreateText(char value) => value < 128 ? AsciiText[value] : value.ToString();

    // The CMap is scanned directly instead of with regular expressions. Each scan reproduces the matches
    // of the patterns it replaced: sections are "begin...end" keywords matched without regard to case
    // with the shortest body, and entries are hex strings of [0-9A-Fa-f], whitespace or NUL characters.

    /// <summary>Character offsets of up to three hex-string groups of one entry.</summary>
    private struct HexGroups {
        internal int Start0, End0, Start1, End1, Start2, End2;

        internal readonly string Value(string text, int group) => group switch {
            0 => text.Substring(Start0, End0 - Start0),
            1 => text.Substring(Start1, End1 - Start1),
            _ => text.Substring(Start2, End2 - Start2)
        };

        internal void Set(int group, int start, int end) {
            switch (group) {
                case 0: Start0 = start; End0 = end; break;
                case 1: Start1 = start; End1 = end; break;
                default: Start2 = start; End2 = end; break;
            }
        }
    }

    private static bool TryFindSection(string text, string begin, string end, ref int position, out int bodyStart, out int bodyEnd) {
        bodyStart = bodyEnd = 0;
        if (position >= text.Length) return false;
        int beginIndex = text.IndexOf(begin, position, StringComparison.OrdinalIgnoreCase);
        if (beginIndex < 0) return false;
        int endIndex = text.IndexOf(end, beginIndex + begin.Length, StringComparison.OrdinalIgnoreCase);
        // Without a closing keyword after this one there is none after any later opening keyword either.
        if (endIndex < 0) return false;
        bodyStart = beginIndex + begin.Length;
        bodyEnd = endIndex;
        position = endIndex + end.Length;
        return true;
    }

    private static bool IsHexEntryCharacter(char value) =>
        value is >= '0' and <= '9' or >= 'A' and <= 'F' or >= 'a' and <= 'f' or '\0' || char.IsWhiteSpace(value);

    /// <summary>Matches consecutive hex strings, separated only by whitespace, starting at <paramref name="start"/>.</summary>
    private static int MatchHexGroupsAt(string text, int start, int limit, int groupCount, ref HexGroups groups) {
        int index = start;
        for (int group = 0; group < groupCount; group++) {
            if (group > 0) {
                while (index < limit && char.IsWhiteSpace(text[index])) index++;
            }
            if (index >= limit || text[index] != '<') return -1;
            int valueStart = ++index;
            while (index < limit && IsHexEntryCharacter(text[index])) index++;
            if (index == valueStart || index >= limit || text[index] != '>') return -1;
            groups.Set(group, valueStart, index);
            index++;
        }
        return index;
    }

    /// <summary>Finds the next entry of <paramref name="groupCount"/> hex strings at or after <paramref name="position"/>.</summary>
    private static bool TryMatchHexEntry(string text, ref int position, int limit, int groupCount, out HexGroups groups) {
        groups = default;
        while (position < limit) {
            int start = text.IndexOf('<', position, limit - position);
            if (start < 0) {
                position = limit;
                return false;
            }
            int end = MatchHexGroupsAt(text, start, limit, groupCount, ref groups);
            if (end >= 0) {
                position = end;
                return true;
            }
            position = start + 1;
        }
        return false;
    }

    /// <summary>Finds the next "&lt;from&gt; &lt;to&gt; [destinations]" range entry; the destinations end at the first ']'.</summary>
    private static bool TryMatchRangeArrayEntry(string text, ref int position, out HexGroups groups,
        out int destinationsStart, out int destinationsEnd) {
        groups = default;
        destinationsStart = destinationsEnd = 0;
        int nextClose = -1;
        while (position < text.Length) {
            int start = text.IndexOf('<', position);
            if (start < 0) break;
            int index = MatchHexGroupsAt(text, start, text.Length, 2, ref groups);
            if (index >= 0) {
                while (index < text.Length && char.IsWhiteSpace(text[index])) index++;
                if (index < text.Length && text[index] == '[') {
                    if (nextClose <= index) nextClose = text.IndexOf(']', index + 1);
                    // With no ']' left, no later entry can close either.
                    if (nextClose < 0) break;
                    destinationsStart = index + 1;
                    destinationsEnd = nextClose;
                    position = nextClose + 1;
                    return true;
                }
            }
            position = start + 1;
        }
        position = text.Length;
        return false;
    }

    private static string RemoveRangeArrayEntries(string body) {
        int position = 0, copied = 0;
        StringBuilder? remaining = null;
        while (TryMatchRangeArrayEntry(body, ref position, out HexGroups groups, out _, out _)) {
            // The entry begins at its first hex string, one character before the group.
            int entryStart = groups.Start0 - 1;
            remaining ??= new StringBuilder(body.Length);
            remaining.Append(body, copied, entryStart - copied);
            copied = position;
        }
        if (remaining is null) return body;
        remaining.Append(body, copied, body.Length - copied);
        return remaining.ToString();
    }

    private void AddMap(string srcHex, string dstHex) => AddMapSlice(srcHex, 0, srcHex.Length, dstHex, 0, dstHex.Length);

    private void AddMapSlice(string source, int sourceStart, int sourceEnd, string destination, int destinationStart, int destinationEnd) {
        if (HasReachedMappingLimit()) {
            return;
        }

        _processedMappings++;

        if (destinationEnd - destinationStart > MaxDestinationHexCharactersWithWhitespace) {
            IsIncomplete = true;
            return;
        }

        int destinationDigits = CountHexDigits(destination, destinationStart, destinationEnd);
        if (destinationDigits > MaxDestinationTextCharacters * 4 ||
            !TryReadCode(source, sourceStart, sourceEnd, out uint code, out int sourceDigits) ||
            sourceDigits == 0 || sourceDigits > MaxSourceCodeBytes * 2) {
            return;
        }

        SetMapping((sourceDigits + 1) / 2, code, ReadText(destination, destinationStart, destinationEnd, destinationDigits));
    }

    // An entry such as "<0041> <0041>" takes 14 characters with its line end, so the body bounds what is reserved for it.
    // The rest of the body can be padding, so only a small reservation is made; larger maps grow as they fill.
    private void ReserveMappings(int bodyLength) {
        if (_reversibleMappings.Count > 0) return;
        _twoByteCapacity = Math.Min(bodyLength / 14, MaxReservedMappings);
        _reversibleMappings.Capacity = Math.Max(_reversibleMappings.Capacity, _twoByteCapacity);
    }

    private void SetMapping(int keyBytes, uint code, string text) {
        _maxKeyBytes = Math.Max(_maxKeyBytes, keyBytes);
        string? previous;
        if (keyBytes == 1) {
            _oneByteMap ??= new string?[256];
            previous = _oneByteMap[code];
            if (previous == null) _oneByteCount++;
            _oneByteMap[code] = text;
        } else if (keyBytes == 2) {
            _twoByteMap ??= new Dictionary<int, string>(_twoByteCapacity);
            if (!_twoByteMap.TryGetValue((int)code, out previous)) _twoByteUnits?.Remove((int)code);
            _twoByteMap[(int)code] = text;
        } else {
            _longMap ??= new SortedDictionary<ulong, string>();
            _longMap.TryGetValue(CreateKey(keyBytes, code), out previous);
            _longMap[CreateKey(keyBytes, code)] = text;
        }

        _retainedMappingTextCharacters += text.Length - (previous?.Length ?? -keyBytes * 2);
        if (text.Length > 0 && text.Length <= MaxReverseMappingTextCharacters) {
            _reversibleMappings.Add(new ReversibleMapping(CreateKey(keyBytes, code), text, '\0', 1));
            _retainedReverseTextCharacters += text.Length;
            _retainedReverseCodeCharacters += keyBytes * 2;
        }
    }

    /// <summary>Maps the codes of a range that have no mapping yet. A range over a whole block of codes does not know better than their own entries.</summary>
    private void SetUnmappedUnitRange(int from, char first, int count) {
        int start = 0;
        for (int index = 0; index <= count; index++) {
            if (index < count && _twoByteUnits?.TryGet(from + index, out _) != true && _twoByteMap?.ContainsKey(from + index) != true) continue;
            if (index > start) SetUnitRange(from + start, (char)(first + start), index - start);
            start = index + 1;
        }
    }

    private void SetUnitRange(int from, char first, int count) {
        _maxKeyBytes = Math.Max(_maxKeyBytes, 2);
        _twoByteUnits ??= new TwoByteUnits();
        for (int index = 0; index < count; index++) {
            if (_twoByteMap != null && _twoByteMap.TryGetValue(from + index, out string? previous)) {
                _twoByteMap.Remove(from + index);
                _retainedMappingTextCharacters -= previous.Length + 4;
            }
            _twoByteUnits.Set(from + index, (char)(first + index));
        }
        _reversibleMappings.Add(new ReversibleMapping(CreateKey(2, (uint)from), null, first, count));
        _reversePages ??= new bool[256];
        for (int page = first >> 8; page <= (first + count - 1) >> 8; page++) {
            if (_reversePages[page]) continue;
            _reversePages[page] = true;
            _reversePageCount++;
        }
    }

    private ReverseMapNode GetReverseMap() {
        ReverseMapNode? root = Volatile.Read(ref _reverseMapRoot);
        if (root != null) return root;
        lock (_reversibleMappings) {
            if (_reverseMapRoot != null) return _reverseMapRoot;
            root = new ReverseMapNode();
            foreach (ReversibleMapping mapping in _reversibleMappings) {
                if (mapping.Text == null) {
                    _reverseUnits ??= new TwoByteUnits();
                    for (int index = 0; index < mapping.Count; index++) {
                        char unit = (char)(mapping.FirstUnit + index);
                        if (_reverseUnits.TryGet(unit, out _) || root.TryGet(unit, out ReverseMapNode known) && known.CodeHex != null) continue;
                        _reverseUnits.Set(unit, (char)(mapping.Key + (uint)index));
                    }
                    continue;
                }
                if (mapping.Text.Length == 1 && _reverseUnits != null && _reverseUnits.TryGet(mapping.Text[0], out _)) continue;
                ReverseMapNode node = root;
                foreach (char character in mapping.Text) {
                    if (node.TryGetOrAdd(character, ref _reverseMapNodeCount, MaxReverseMapNodes, out node)) continue;
                    _reverseMapBudgetExhausted = true;
                    break;
                }

                if (_reverseMapBudgetExhausted) break;
                node.CodeHex ??= FormatKey(mapping.Key);
            }
            Volatile.Write(ref _reverseMapRoot, root);
            return root;
        }
    }

    /// <summary>Tells whether an entry that was found can still be added, and notes when it cannot.</summary>
    private bool CanAddMapping() {
        if (!HasReachedMappingLimit()) return true;
        IsIncomplete = true;
        return false;
    }

    private bool HasReachedMappingLimit() => _processedMappings >= MaxMappings;

    private static string RemoveHexWhitespace(string value) {
        bool hasWhitespace = false;
        for (int i = 0; i < value.Length; i++) {
            if (char.IsWhiteSpace(value[i]) || value[i] == '\0') {
                hasWhitespace = true;
                break;
            }
        }

        if (!hasWhitespace) {
            return value;
        }

        var sb = new System.Text.StringBuilder(value.Length);
        for (int i = 0; i < value.Length; i++) {
            if (!char.IsWhiteSpace(value[i]) && value[i] != '\0') {
                sb.Append(value[i]);
            }
        }

        return sb.ToString();
    }

    private static IEnumerable<string> ReadHexArrayEntries(string body) {
        int index = 0;
        while (index < body.Length) {
            int start = body.IndexOf('<', index);
            if (start < 0) {
                yield break;
            }

            int end = body.IndexOf('>', start + 1);
            if (end < 0) {
                yield break;
            }

            yield return body.Substring(start + 1, end - start - 1);
            index = end + 1;
        }
    }

    public string MapBytes(byte[] bytes) => MapBytes(bytes, PdfReadLimits.DefaultMaxDecodedTextCharacters);

    internal string MapBytes(byte[] bytes, int maxOutputCharacters) =>
        MapBytesCore(bytes, maxOutputCharacters, allowUnmappedBytes: true, out _);

    /// <summary>Maps every supplied code without falling back to raw bytes.</summary>
    internal bool TryMapBytes(byte[] bytes, int maxOutputCharacters, out string decoded) {
        decoded = MapBytesCore(bytes, maxOutputCharacters, allowUnmappedBytes: false, out bool allMapped);
        return allMapped;
    }

    /// <summary>Maps exactly one code of <paramref name="length"/> bytes, without combining shorter entries.</summary>
    internal bool TryMapCode(byte[] bytes, int offset, int length, out string text) {
        text = string.Empty;
        if (length < 1 || length > MaxSourceCodeBytes || offset < 0 || offset + length > bytes.Length ||
            !TryGetMapping(bytes, offset, length, out string? mapped) || mapped is null) return false;
        text = mapped;
        return true;
    }

    /// <summary>Byte length of the longest source code.</summary>
    internal int MaxCodeBytes => _maxKeyBytes;

    /// <summary>True when no code is shorter or longer than two bytes.</summary>
    internal bool HasOnlyTwoByteCodes => _oneByteMap is null && _longMap is null;

    /// <summary>Counts raw fallback bytes without materializing a second decoded text buffer.</summary>
    internal int CountUnmappedCodeBytes(byte[] bytes, Action? cancellationCheck) {
        int unmapped = 0;
        for (int index = 0; index < bytes.Length;) {
            cancellationCheck?.Invoke();
            int used = 0;
            for (int length = Math.Min(_maxKeyBytes, bytes.Length - index); length >= 1; length--) {
                if (TryGetMapping(bytes, index, length, out _)) {
                    used = length;
                    break;
                }
            }
            if (used == 0) { unmapped++; used = 1; }
            index += used;
        }
        return unmapped;
    }

    private string MapBytesCore(byte[] bytes, int maxOutputCharacters, bool allowUnmappedBytes, out bool allMapped) {
        if (maxOutputCharacters <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maxOutputCharacters), maxOutputCharacters, "Maximum decoded text characters must be positive.");
        }

        allMapped = true;
        System.Text.StringBuilder? sb = null;
        for (int i = 0; i < bytes.Length;) {
            // Greedy match up to _maxKeyBytes (1-2 bytes typical)
            int max = Math.Min(_maxKeyBytes, bytes.Length - i);
            string? mapped = null; int used = 0;
            for (int len = max; len >= 1; len--) {
                if (TryGetMapping(bytes, i, len, out var s)) { mapped = s; used = len; break; }
            }
            if (mapped is null) {
                allMapped = false;
                if (!allowUnmappedBytes) {
                    if (sb != null) ReleaseMapBuilder(sb);
                    return string.Empty;
                }
            }
            int appendLength = mapped?.Length ?? 1;
            long nextLength = (long)(sb?.Length ?? 0) + appendLength;
            if (nextLength > maxOutputCharacters) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxDecodedTextCharacters), maxOutputCharacters, nextLength);
            }

            if (i == 0 && mapped is not null && used == bytes.Length) return mapped;
            sb ??= TakeMapBuilder();
            if (mapped is null) { sb.Append((char)bytes[i]); i++; } else { sb.Append(mapped); i += used; }
        }
        if (sb == null) return string.Empty;
        string result = sb.ToString();
        ReleaseMapBuilder(sb);
        return result;
    }

    // Every shown run is mapped through here, so one builder per thread is reused instead of growing a new one per run.
    [ThreadStatic]
    private static System.Text.StringBuilder? t_mapBuilder;
    private const int MaximumRetainedMapBuilderCapacity = 4096;

    private static System.Text.StringBuilder TakeMapBuilder() {
        System.Text.StringBuilder? builder = t_mapBuilder;
        if (builder == null) return new System.Text.StringBuilder();
        t_mapBuilder = null;
        builder.Clear();
        return builder;
    }

    private static void ReleaseMapBuilder(System.Text.StringBuilder builder) {
        if (builder.Capacity <= MaximumRetainedMapBuilderCapacity) t_mapBuilder = builder;
    }

    public bool TryEncodeText(string text, out string hex) {
        Guard.NotNull(text, nameof(text));

        var sb = new System.Text.StringBuilder(text.Length * 4);
        if (!TryEncodeTextCodes(text, out IReadOnlyList<string> codeHexValues)) {
            hex = string.Empty;
            return false;
        }

        foreach (string codeHex in codeHexValues) {
            sb.Append(codeHex);
        }

        hex = sb.ToString();
        return true;
    }

    internal bool TryEncodeTextCodes(string text, out IReadOnlyList<string> codeHexValues) {
        Guard.NotNull(text, nameof(text));

        var codes = new List<string>();
        ReverseMapNode reverseMap = GetReverseMap();
        for (int index = 0; index < text.Length;) {
            string? codeHex = null;
            int matchedLength = 0;
            if (_reverseUnits != null && _reverseUnits.TryGet(text[index], out char code)) {
                codeHex = FormatKey(CreateKey(2, code));
                matchedLength = 1;
            }
            ReverseMapNode node = reverseMap;
            int maxLength = Math.Min(MaxReverseMappingTextCharacters, text.Length - index);
            for (int length = 1; length <= maxLength; length++) {
                if (!node.TryGet(text[index + length - 1], out node)) {
                    break;
                }

                if (node.CodeHex != null) {
                    codeHex = node.CodeHex;
                    matchedLength = length;
                }
            }

            if (codeHex == null) {
                codeHexValues = Array.Empty<string>();
                return false;
            }

            codes.Add(codeHex);
            index += matchedLength;
        }

        codeHexValues = codes;
        return true;
    }

    /// <summary>A mapping in file order: a code with its text, or a range of codes whose characters ascend with them.</summary>
    private readonly struct ReversibleMapping {
        internal ReversibleMapping(ulong key, string? text, char firstUnit, int count) {
            Key = key; Text = text; FirstUnit = firstUnit; Count = count;
        }

        internal ulong Key { get; }
        internal string? Text { get; }
        internal char FirstUnit { get; }
        internal int Count { get; }
    }

    /// <summary>One optional character for each of the 65,536 two-byte values, in pages of 256.</summary>
    private sealed class TwoByteUnits {
        private readonly Page?[] _pages = new Page?[256];
        private int _pageCount;

        internal int Count { get; private set; }

        internal long RetainedBytes => GetRetainedBytes(_pageCount);

        internal static long GetRetainedBytes(int pages) => 2100L + pages * 640L;

        internal bool TryGet(int code, out char unit) {
            unit = '\0';
            Page? page = _pages[code >> 8];
            if (page == null || !page.Has(code & 0xFF)) return false;
            unit = page.Units[code & 0xFF];
            return true;
        }

        internal void Set(int code, char unit) {
            Page? page = _pages[code >> 8];
            if (page == null) {
                _pages[code >> 8] = page = new Page();
                _pageCount++;
            }
            int index = code & 0xFF;
            if (!page.Has(index)) Count++;
            page.Present[index >> 5] |= 1U << (index & 31);
            page.Units[index] = unit;
        }

        internal void Remove(int code) {
            if (!TryGet(code, out _)) return;
            Count--;
            int index = code & 0xFF;
            _pages[code >> 8]!.Present[index >> 5] &= ~(1U << (index & 31));
        }

        private sealed class Page {
            internal readonly char[] Units = new char[256];
            internal readonly uint[] Present = new uint[256 / 32];

            internal bool Has(int index) => (Present[index >> 5] & 1U << (index & 31)) != 0;
        }
    }

    private sealed class ReverseMapNode {
        private Dictionary<char, ReverseMapNode>? _children;

        internal string? CodeHex { get; set; }

        internal bool TryGetOrAdd(char value, ref int nodeCount, int maximumNodes, out ReverseMapNode child) {
            if (_children != null && _children.TryGetValue(value, out ReverseMapNode? existing)) {
                child = existing;
                return true;
            }

            if (nodeCount >= maximumNodes) {
                child = null!;
                return false;
            }

            _children ??= new Dictionary<char, ReverseMapNode>();
            child = new ReverseMapNode();
            _children[value] = child;
            nodeCount++;
            return true;
        }

        internal bool TryGet(char value, out ReverseMapNode child) {
            if (_children != null && _children.TryGetValue(value, out ReverseMapNode? match)) {
                child = match;
                return true;
            }

            child = null!;
            return false;
        }
    }

    private bool TryGetMapping(byte[] bytes, int start, int byteCount, out string? mapped) {
        if (byteCount == 1) {
            mapped = _oneByteMap?[bytes[start]];
            return mapped != null;
        }
        if (byteCount == 2) {
            int code = (bytes[start] << 8) | bytes[start + 1];
            if (_twoByteUnits != null && _twoByteUnits.TryGet(code, out char unit)) {
                mapped = CreateText(unit);
                return true;
            }
            mapped = null;
            return _twoByteMap != null && _twoByteMap.TryGetValue(code, out mapped);
        }
        mapped = null;
        return _longMap != null && _longMap.TryGetValue(CreateKey(bytes, start, byteCount), out mapped);
    }

    private static readonly string[] KeyFormats = { "X0", "X2", "X4", "X6", "X8" };

    private static ulong CreateKey(int byteCount, uint code) => ((ulong)(uint)byteCount << 32) | code;

    private static ulong CreateKey(byte[] bytes, int start, int byteCount) {
        uint code = 0;
        for (int index = 0; index < byteCount; index++) {
            code = (code << 8) | bytes[start + index];
        }

        return CreateKey(byteCount, code);
    }

    private static string FormatKey(ulong key) =>
        ((uint)key).ToString(KeyFormats[(int)(key >> 32)], System.Globalization.CultureInfo.InvariantCulture);

}
