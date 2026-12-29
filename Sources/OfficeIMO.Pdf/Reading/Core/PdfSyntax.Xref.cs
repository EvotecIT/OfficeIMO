namespace OfficeIMO.Pdf;

internal static partial class PdfSyntax {
    private const int MaximumXrefObjectCharacters = 1_000_000;

    private sealed class XrefObjectScanBudget {
        private readonly long _maximum;
        private readonly PdfReadLimits _limits;
        private readonly System.Diagnostics.Stopwatch? _parseTimer;
        private long _used;
        private int _steps;

        internal XrefObjectScanBudget(PdfReadLimits limits, System.Diagnostics.Stopwatch? parseTimer = null) {
            _limits = limits;
            _parseTimer = parseTimer;
            MaximumPerObject = Math.Min(MaximumXrefObjectCharacters, limits.MaxObjectCharacters);
            _maximum = limits.MaxInputBytes;
        }

        internal int MaximumPerObject { get; }

        /// <summary>Cross-reference streams of earlier revisions that a later one freed or replaced, by offset.</summary>
        internal Dictionary<int, PdfIndirectObject> FormerXrefStreams { get; } = new();

        /// <summary>Checks the parsing time now and then; called for every entry.</summary>
        internal void CheckTime() {
            if (_parseTimer is not null && (++_steps & 1023) == 0) ThrowIfParsingTimeExceeded(_parseTimer, _limits);
        }

        internal void Charge(long characters) {
            if (characters <= 0) return;
            _used = checked(_used + characters);
            if (_used > _maximum) {
                throw PdfReadLimit.Exceeded(nameof(PdfLoadOptions.MaxInputBytes), _maximum, _used);
            }
        }
    }

    private static void ResolveIndirectStreamLengths(
        Dictionary<int, PdfIndirectObject> map,
        PdfByteContentText text,
        List<(int Id, int Generation, int DataStart)> streamLocations,
        PdfReadLimits limits,
        bool retainSourceSlices,
        System.Threading.CancellationToken cancellationToken) {
        foreach (var streamLocation in streamLocations) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!map.TryGetValue(streamLocation.Id, out var indirect) || indirect.Value is not PdfStream stream) {
                continue;
            }

            if (!TryGetResolvedLength(stream.Dictionary, map, out int byteLen)) {
                continue;
            }

            int byteStart = streamLocation.DataStart;
            if (byteStart < 0 || byteLen < 0 || byteStart > text.Length - byteLen) {
                continue;
            }

            if (stream.DataLength == byteLen) {
                continue;
            }

            if (byteLen > limits.MaxRawStreamBytes) {
                throw PdfReadLimit.Exceeded(nameof(limits.MaxRawStreamBytes), limits.MaxRawStreamBytes, byteLen);
            }

            // A length that does not lead to the stream's end was already corrected from its endstream boundary.
            if (!TryGetDeclaredEndStreamIndex(text, byteStart, byteLen, text.Length, out _)) {
                continue;
            }

            PdfStream corrected = text.CreateStream(stream.Dictionary, byteStart, byteLen, retainSourceSlices,
                cancellationToken, stream.DecodingFailed, stream.DecodingError);
            map[streamLocation.Id] = new PdfIndirectObject(streamLocation.Id, streamLocation.Generation, corrected);
        }
    }

    private static bool ApplyClassicXrefEntries(
        Dictionary<int, PdfIndirectObject> map,
        PdfByteContentText text,
        Dictionary<int, int> parsedOffsets,
        HashSet<int> activeObjectNumbers,
        PdfReadLimits limits,
        XrefObjectScanBudget scanBudget,
        PdfDecodedStreamBudget decodedStreamBudget,
        Action reportIncompleteXref,
        out bool appliedClassicEntries,
        System.Threading.CancellationToken cancellationToken) {
        appliedClassicEntries = false;
        if (!TryGetLatestStartXrefOffset(text, out int activeXrefOffset, cancellationToken)) {
            return false;
        }

        var tables = GetClassicXrefTableChain(text, activeXrefOffset, limits, cancellationToken);
        if (tables.Count == 0) {
            return false;
        }

        appliedClassicEntries = true;
        bool appliedXrefStream = false;
        var parsedObjectsByOffset = CreateParsedObjectsByOffset(map, parsedOffsets, cancellationToken);
        foreach (var table in tables) {
            cancellationToken.ThrowIfCancellationRequested();
            ApplyClassicXrefTableEntries(map, parsedOffsets, text, table.Entries, scanBudget, activeObjectNumbers, parsedObjectsByOffset, cancellationToken);
            if (table.XrefStreamOffset.HasValue) {
                appliedXrefStream = ApplyXrefStreamAtOffset(map, parsedOffsets, text, table.XrefStreamOffset.Value, parsedObjectsByOffset, scanBudget, decodedStreamBudget, reportIncompleteXref, cancellationToken) || appliedXrefStream;
            }
        }

        return appliedXrefStream;
    }

    // Objects the indirect-object scan already parsed, by their offset. An xref entry that points at one of these
    // offsets reuses that object instead of parsing the same bytes again.
    private static Dictionary<int, PdfIndirectObject?> CreateParsedObjectsByOffset(
        Dictionary<int, PdfIndirectObject> map,
        Dictionary<int, int> parsedOffsets,
        System.Threading.CancellationToken cancellationToken) {
        var parsedObjectsByOffset = new Dictionary<int, PdfIndirectObject?>(parsedOffsets.Count);
        foreach (KeyValuePair<int, int> parsedOffset in parsedOffsets) {
            cancellationToken.ThrowIfCancellationRequested();
            if (map.TryGetValue(parsedOffset.Key, out PdfIndirectObject? parsedObject)) {
                parsedObjectsByOffset[parsedOffset.Value] = parsedObject;
            }
        }
        return parsedObjectsByOffset;
    }

    private static void ApplyClassicXrefTableEntries(
        Dictionary<int, PdfIndirectObject> map,
        Dictionary<int, int> parsedOffsets,
        PdfByteContentText text,
        IReadOnlyList<(int ObjectNumber, int Offset, int Generation, bool InUse)> entries,
        XrefObjectScanBudget scanBudget,
        HashSet<int>? activeObjectNumbers = null,
        Dictionary<int, PdfIndirectObject?>? parsedObjectsByOffset = null,
        System.Threading.CancellationToken cancellationToken = default) {
        parsedObjectsByOffset ??= new Dictionary<int, PdfIndirectObject?>();
        foreach (var entry in entries) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!entry.InUse) {
                if (entry.ObjectNumber != 0) {
                    map.Remove(entry.ObjectNumber);
                    parsedOffsets.Remove(entry.ObjectNumber);
                    activeObjectNumbers?.Remove(entry.ObjectNumber);
                }

                continue;
            }

            if (entry.Offset <= 0 ||
                entry.Offset >= text.Length) {
                continue;
            }

            if (!parsedObjectsByOffset.TryGetValue(entry.Offset, out PdfIndirectObject? parsed)) {
                parsed = TryParseIndirectObjectAt(text, entry.Offset, map, scanBudget, out PdfIndirectObject candidate, cancellationToken)
                    ? candidate
                    : null;
                parsedObjectsByOffset[entry.Offset] = parsed;
            }

            if (parsed is not null &&
                parsed.ObjectNumber == entry.ObjectNumber &&
                parsed.Generation == entry.Generation) {
                map[entry.ObjectNumber] = parsed;
                parsedOffsets[entry.ObjectNumber] = entry.Offset;
                activeObjectNumbers?.Add(entry.ObjectNumber);
            }
        }
    }

    private static List<(int Offset, (int ObjectNumber, int Offset, int Generation, bool InUse)[] Entries, int? XrefStreamOffset)> GetClassicXrefTableChain(PdfByteContentText text, int activeXrefOffset, PdfReadLimits limits,
        System.Threading.CancellationToken cancellationToken = default) {
        var newestToOldest = new List<(int Offset, (int ObjectNumber, int Offset, int Generation, bool InUse)[] Entries, int? XrefStreamOffset)>();
        var visited = new HashSet<int>();
        int currentOffset = SkipXrefPadding(text, activeXrefOffset);
        while (visited.Add(currentOffset) &&
            TryParseClassicXrefTable(text, currentOffset, out var entries, out int? previousOffset, out _, out int? xrefStreamOffset, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            ThrowIfXrefChainTooLong(newestToOldest.Count, limits);
            newestToOldest.Add((currentOffset, entries, xrefStreamOffset));
            if (!previousOffset.HasValue) {
                break;
            }

            currentOffset = SkipXrefPadding(text, previousOffset.Value);
        }

        newestToOldest.Reverse();
        return newestToOldest;
    }

    private static bool TryParseClassicXrefTable(PdfByteContentText text, int offset, out (int ObjectNumber, int Offset, int Generation, bool InUse)[] entries, out int? previousOffset, out string trailerRaw, out int? xrefStreamOffset,
        System.Threading.CancellationToken cancellationToken = default) =>
        TryParseClassicXrefTable(text, offset, out entries, out previousOffset, out trailerRaw, out xrefStreamOffset, requireComplete: false, cancellationToken);

    /// <summary>Recovery keeps bounded partial entries; redaction proof requires complete sections and trailers.</summary>
    private static bool TryParseClassicXrefTable(PdfByteContentText text, int offset, out (int ObjectNumber, int Offset, int Generation, bool InUse)[] entries, out int? previousOffset, out string trailerRaw, out int? xrefStreamOffset,
        bool requireComplete, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ClassicXrefSectionMemo? memo = ClassicXrefSectionMemo.Current;
        if (memo is null || !ReferenceEquals(memo.Source, text.Source)) {
            return ParseClassicXrefTable(text, offset, out entries, out previousOffset, out trailerRaw, out xrefStreamOffset, requireComplete, cancellationToken);
        }

        if (!memo.TryGet(offset, requireComplete, out ClassicXrefSection section)) {
            bool parsed = ParseClassicXrefTable(text, offset, out entries, out previousOffset, out trailerRaw, out xrefStreamOffset, requireComplete, cancellationToken) &&
                memo.TryRetainTrailer(trailerRaw.Length, text.Length);
            section = new ClassicXrefSection(parsed, entries, previousOffset, trailerRaw, xrefStreamOffset);
            memo.Add(offset, requireComplete, section);
        }

        entries = section.Entries;
        previousOffset = section.PreviousOffset;
        trailerRaw = section.TrailerRaw;
        xrefStreamOffset = section.XrefStreamOffset;
        return section.Parsed;
    }

    private static bool ParseClassicXrefTable(PdfByteContentText text, int offset, out (int ObjectNumber, int Offset, int Generation, bool InUse)[] entries, out int? previousOffset, out string trailerRaw, out int? xrefStreamOffset,
        bool requireComplete, System.Threading.CancellationToken cancellationToken) {
        entries = Array.Empty<(int ObjectNumber, int Offset, int Generation, bool InUse)>();
        previousOffset = null;
        trailerRaw = string.Empty;
        xrefStreamOffset = null;
        if (offset < 0 ||
            offset + 4 > text.Length ||
            !MatchesAt(text, offset, "xref") ||
            !HasKeywordBoundary(text, offset - 1, 0, text.Length) ||
            !HasKeywordBoundary(text, offset + 4, 0, text.Length)) {
            return false;
        }

        int trailerIndex = IndexOfKeywordCancellable(text, "trailer", offset + 4, text.Length, cancellationToken);
        if (trailerIndex < 0) {
            return false;
        }

        int position = offset + 4;
        // Proof walks the whole table, which the trailer already bounds. Only recovery needs the cap.
        int sectionEnd = requireComplete ? trailerIndex : (int)Math.Min((long)trailerIndex, (long)position + 2_000_000L);
        // The structural section estimate is deliberately capped. Growth uses pooled
        // arrays, and only the observed entries become a retained managed array.
        using var entryBuilder = new PdfPooledValueBuilder<(int ObjectNumber, int Offset, int Generation, bool InUse)>(
            PdfCollectionSizing.BoundedInitialCapacity((sectionEnd - position) / 20, 256));
        bool hasEmptySubsection = false;
        while (TryReadXrefLine(text, ref position, sectionEnd, out int lineStart, out int lineEnd, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (IsWhiteSpaceRange(text, lineStart, lineEnd)) continue;
            int tokenPosition = lineStart;
            if (!TryReadXrefToken(text, ref tokenPosition, lineEnd, out int firstStart, out int firstLength, cancellationToken) ||
                !TryReadXrefToken(text, ref tokenPosition, lineEnd, out int countStart, out int countLength, cancellationToken) ||
                !TryParseXrefInteger(text, firstStart, firstLength, out int firstObjectNumber) ||
                !TryParseXrefInteger(text, countStart, countLength, out int count) ||
                firstObjectNumber < 0 ||
                count < 0 ||
                count > 1_000_000 ||
                requireComplete && (long)firstObjectNumber + count > int.MaxValue) {
                if (requireComplete) return false;
                continue;
            }

            if (requireComplete && TryReadXrefToken(text, ref tokenPosition, lineEnd, out _, out _, cancellationToken)) return false;
            hasEmptySubsection |= count == 0;
            // The entry of object 0 heads the table, so a section that starts at 1 with it is numbered one too high.
            if (!requireComplete && firstObjectNumber == 1 && entryBuilder.Count == 0 &&
                IsNumberedOneTooHigh(text, position, sectionEnd, count, cancellationToken)) firstObjectNumber = 0;
            for (int i = 0; i < count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (TryReadStandardXrefEntry(text, position, sectionEnd, out int standardOffset, out int standardGeneration, out bool inUse)) {
                    entryBuilder.Add((firstObjectNumber + i, standardOffset, standardGeneration, inUse));
                    position += StandardXrefEntryLength;
                    continue;
                }

                if (!TryReadXrefLine(text, ref position, sectionEnd, out lineStart, out lineEnd, cancellationToken)) {
                    entries = entryBuilder.ToArray();
                    return !requireComplete && entries.Length > 0;
                }

                tokenPosition = lineStart;
                if (!TryReadXrefToken(text, ref tokenPosition, lineEnd, out int offsetStart, out int offsetLength, cancellationToken) ||
                    !TryReadXrefToken(text, ref tokenPosition, lineEnd, out int generationStart, out int generationLength, cancellationToken) ||
                    !TryReadXrefToken(text, ref tokenPosition, lineEnd, out int statusStart, out int statusLength, cancellationToken) ||
                    !TryParseXrefInteger(text, offsetStart, offsetLength, out int objectOffset) ||
                    !TryParseXrefInteger(text, generationStart, generationLength, out int generation)) {
                    if (requireComplete) return false;
                    continue;
                }
                if (requireComplete && (objectOffset < 0 || generation < 0 || generation > 65535 ||
                    TryReadXrefToken(text, ref tokenPosition, lineEnd, out _, out _, cancellationToken))) return false;

                if (statusLength == 1 && text[statusStart] == 'n') {
                    entryBuilder.Add((firstObjectNumber + i, objectOffset, generation, true));
                } else if (statusLength == 1 && text[statusStart] == 'f') {
                    entryBuilder.Add((firstObjectNumber + i, objectOffset, generation, false));
                } else if (requireComplete) return false;
            }
        }

        entries = entryBuilder.ToArray();
        // An empty section can still own a hybrid supplement and a predecessor.
        if (entries.Length == 0 && !hasEmptySubsection) {
            return false;
        }

        int dictStart = -1;
        int trailerSearchLimit = text.Length;
        const int searchWindow = 65536;
        for (long search = trailerIndex; search < trailerSearchLimit; search += searchWindow) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = (int)Math.Min(trailerSearchLimit - search, searchWindow + 1L);
            dictStart = text.IndexOf("<<", (int)search, count);
            if (dictStart >= 0) break;
        }
        if (requireComplete && (dictStart < 0 || dictStart != SkipWhitespaceAndComments(text, trailerIndex + 7, text.Length, cancellationToken))) return false;
        bool completeTrailer = false;
        if (dictStart >= 0) {
            int dictionaryLimit = (int)Math.Min((long)text.Length, (long)dictStart + 1_000_002L);
            int dictEnd = FindDictEnd(text, dictStart, dictionaryLimit, cancellationToken);
            if (dictEnd > dictStart) {
                trailerRaw = SafeSliceCancellable(text, trailerIndex, dictEnd - trailerIndex, 1_000_000, cancellationToken);
                int dictTextStart = dictStart + 2;
                int dictTextLength = SafeSliceLength(text.Length, ref dictTextStart, dictEnd - (dictStart + 2), 1_000_000);
                try {
                    PdfDictionary trailer = ParseDictionary(text, dictTextStart, dictTextLength, null, true, cancellationToken);
                    if (requireComplete && trailer.HasIncompleteSyntax) return false;
                    if (requireComplete && (trailer.Items.TryGetValue("Prev", out PdfObject? prev) && !TryReadXrefInteger(prev, out _) ||
                        trailer.Items.TryGetValue("XRefStm", out PdfObject? hybrid) && !TryReadXrefInteger(hybrid, out _))) return false;
                    completeTrailer = true;
                    previousOffset = GetPreviousXrefOffset(trailer);

                    if (trailer.Get<PdfNumber>("XRefStm") is PdfNumber xrefStream &&
                        xrefStream.Value >= 0 &&
                        xrefStream.Value <= int.MaxValue) {
                        xrefStreamOffset = (int)Math.Floor(xrefStream.Value);
                    }
                } catch (Exception ex) when (ex is not OutOfMemoryException && ex is not OperationCanceledException) {
                    previousOffset = null;
                    xrefStreamOffset = null;
                }
            }
        }

        return !requireComplete || completeTrailer;
    }

    private const int StandardXrefEntryLength = 20;

    private static bool IsNumberedOneTooHigh(PdfByteContentText text, int position, int end, int count, System.Threading.CancellationToken cancellationToken) {
        for (int number = 0; number < count; number++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!TryReadXrefEntry(text, ref position, end, out int offset, out int generation, out bool inUse, cancellationToken)) return false;
            if (number == 0) {
                if (inUse || offset != 0 || generation != 65535) return false;
            } else if (inUse) {
                // Object 1 of an update can be free as well, so the first object in use has to say which number it has.
                return offset >= 0 && offset < text.Length && TryReadIndirectObjectHeaderAt(text, offset, text.Length, out IndirectObjectHeader header, cancellationToken: cancellationToken) &&
                    header.ObjectNumber == number;
            }
        }
        return false;
    }

    private static bool TryReadXrefEntry(PdfByteContentText text, ref int position, int end, out int offset, out int generation, out bool inUse,
        System.Threading.CancellationToken cancellationToken) {
        if (TryReadStandardXrefEntry(text, position, end, out offset, out generation, out inUse)) {
            position += StandardXrefEntryLength;
            return true;
        }
        if (!TryReadXrefLine(text, ref position, end, out int token, out int lineEnd, cancellationToken) ||
            !TryReadXrefToken(text, ref token, lineEnd, out int offsetStart, out int offsetLength, cancellationToken) ||
            !TryReadXrefToken(text, ref token, lineEnd, out int generationStart, out int generationLength, cancellationToken) ||
            !TryReadXrefToken(text, ref token, lineEnd, out int statusStart, out int statusLength, cancellationToken) ||
            !TryParseXrefInteger(text, offsetStart, offsetLength, out offset) ||
            !TryParseXrefInteger(text, generationStart, generationLength, out generation) || statusLength != 1) return false;
        inUse = text[statusStart] == 'n';
        return inUse || text[statusStart] == 'f';
    }

    /// <summary>
    /// Reads an entry written exactly as ISO 32000-2 7.5.4 lays it out: ten digits, five digits, the status and a
    /// two-byte line ending. Any other spelling, or a value outside the usual range, goes to the tolerant reader.
    /// </summary>
    private static bool TryReadStandardXrefEntry(PdfByteContentText text, int position, int end, out int offset, out int generation, out bool inUse) {
        offset = 0;
        generation = 0;
        inUse = false;
        if (position > end - StandardXrefEntryLength || !text.TryGetWholeArray(out byte[]? array)) return false;
        ReadOnlySpan<byte> entry = array.AsSpan(position, StandardXrefEntryLength);
        inUse = entry[17] == (byte)'n';
        if (!inUse && entry[17] != (byte)'f' || entry[10] != (byte)' ' || entry[16] != (byte)' ' ||
            !(entry[18] is (byte)' ' or (byte)'\r' && entry[19] == (byte)'\n' || entry[18] == (byte)' ' && entry[19] == (byte)'\r')) return false;
        // A space, a return and a line feed make the entry a byte longer than the standard one.
        if (entry[19] == (byte)'\r' && position + StandardXrefEntryLength < end && array![position + StandardXrefEntryLength] == (byte)'\n') return false;
        long value = ReadDigits(entry.Slice(0, 10));
        generation = (int)ReadDigits(entry.Slice(11, 5));
        if (value < 0 || value > int.MaxValue || generation < 0 || generation > 65535) return false;
        offset = (int)value;
        return true;

        static long ReadDigits(ReadOnlySpan<byte> digits) {
            long number = 0;
            foreach (byte character in digits) {
                int digit = character - '0';
                if ((uint)digit > 9U) return -1;
                number = number * 10 + digit;
            }
            return number;
        }
    }

    private static bool TryReadXrefLine(PdfByteContentText text, ref int position, int end, out int start, out int lineEnd,
        System.Threading.CancellationToken cancellationToken) {
        start = position;
        if (position >= end) {
            lineEnd = end;
            return false;
        }

        while (position < end && text[position] != '\r' && text[position] != '\n') {
            if ((position & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            position++;
        }
        lineEnd = position;
        if (position < end && text[position++] == '\r' && position < end && text[position] == '\n') position++;
        return true;
    }

    private static bool TryReadXrefToken(PdfByteContentText text, ref int position, int end, out int start, out int length,
        System.Threading.CancellationToken cancellationToken) {
        while (position < end && char.IsWhiteSpace(text[position])) {
            if ((position & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            position++;
        }
        start = position;
        while (position < end && !char.IsWhiteSpace(text[position])) {
            if ((position & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            position++;
        }
        length = position - start;
        return length > 0;
    }

    private static bool TryParseXrefInteger(PdfByteContentText text, int start, int length, out int value) {
        if (length > MaxNumericTokenCharacters) {
            value = default;
            return false;
        }
        return text.TryParseInt32(start, length, out value);
    }

    private static bool ApplyXrefStreamEntries(Dictionary<int, PdfIndirectObject> map, PdfByteContentText text, Dictionary<int, int> parsedOffsets, PdfReadLimits limits, XrefObjectScanBudget scanBudget, PdfDecodedStreamBudget decodedStreamBudget, Action reportIncompleteXref,
        System.Threading.CancellationToken cancellationToken) {
        var xrefStreams = new List<(int ObjectNumber, int Offset, PdfStream Stream)>();
        foreach (var entry in map.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!IsUnbuiltWithOtherType(entry, "XRef") &&
                entry.Value is PdfStream stream &&
                stream.Dictionary.Get<PdfName>("Type")?.Name == "XRef") {
                int offset = parsedOffsets.TryGetValue(entry.ObjectNumber, out int parsedOffset) ? parsedOffset : int.MaxValue;
                xrefStreams.Add((entry.ObjectNumber, offset, stream));
            }
        }

        if (!TryGetLatestStartXrefOffset(text, out int activeXrefOffset, cancellationToken)) {
            return false;
        }

        cancellationToken.ThrowIfCancellationRequested();
        SortXrefStreams(xrefStreams, cancellationToken);
        List<XrefSection> sections = GetXrefChain(text, xrefStreams, activeXrefOffset, map, scanBudget, limits, out _, cancellationToken);
        if (!sections.Exists(static section => section.Stream is not null)) return false;

        // One index serves every section; each section adds what it parses.
        var parsedObjectsByOffset = CreateParsedObjectsByOffset(map, parsedOffsets, cancellationToken);
        foreach (XrefSection section in sections) {
            cancellationToken.ThrowIfCancellationRequested();
            if (section.Stream is not null) {
                ApplyXrefStreamObjectEntries(map, parsedOffsets, text, section.Stream, parsedObjectsByOffset, scanBudget, decodedStreamBudget, reportIncompleteXref, cancellationToken);
                continue;
            }
            ApplyClassicXrefTableEntries(map, parsedOffsets, text, section.Entries, scanBudget, parsedObjectsByOffset: parsedObjectsByOffset, cancellationToken: cancellationToken);
            if (section.HybridStreamOffset.HasValue) {
                ApplyXrefStreamAtOffset(map, parsedOffsets, text, section.HybridStreamOffset.Value, parsedObjectsByOffset, scanBudget, decodedStreamBudget, reportIncompleteXref, cancellationToken);
            }
        }

        return true;
    }

    private static bool ApplyCompressedXrefStreamEntries(Dictionary<int, PdfIndirectObject> map, PdfByteContentText text, Dictionary<int, int> parsedOffsets, PdfReadLimits limits, XrefObjectScanBudget scanBudget, PdfDecodedStreamBudget decodedStreamBudget, Action<int> reportUnreadable, Action<int> reportRelocated, bool rejectRelocation,
        System.Threading.CancellationToken cancellationToken) {
        var xrefStreams = new List<(int ObjectNumber, int Offset, PdfStream Stream)>();
        foreach (var entry in map.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!IsUnbuiltWithOtherType(entry, "XRef") &&
                entry.Value is PdfStream stream &&
                stream.Dictionary.Get<PdfName>("Type")?.Name == "XRef") {
                int offset = parsedOffsets.TryGetValue(entry.ObjectNumber, out int parsedOffset) ? parsedOffset : int.MaxValue;
                xrefStreams.Add((entry.ObjectNumber, offset, stream));
            }
        }

        if (!TryGetLatestStartXrefOffset(text, out int activeXrefOffset, cancellationToken)) {
            return false;
        }

        cancellationToken.ThrowIfCancellationRequested();
        SortXrefStreams(xrefStreams, cancellationToken);
        List<XrefSection> sections = GetXrefChain(text, xrefStreams, activeXrefOffset, map, scanBudget, limits, out _, cancellationToken);
        if (sections.Count == 0) return false;
        int entryCapacity = 0;
        foreach (XrefSection section in sections) if (section.Stream is not null) entryCapacity = Math.Max(entryCapacity, GetXrefEntryCapacity(section.Stream.Dictionary, limits, maximumRows: UndecodedXrefPresizeLimit));
        // Dictionary enumeration follows insertion and removal order, never capacity, so presizing keeps entry order.
        var activeEntries = new Dictionary<int, XrefStreamEntry>(entryCapacity);
        // The object streams are not decoded yet, so the file size alone bounds the entries.
        int maximumObjects = limits.GetMaxCompressedObjects(text.Length, long.MaxValue);
        foreach (XrefSection section in sections) {
            cancellationToken.ThrowIfCancellationRequested();
            ThrowIfTooManyEntries(maximumObjects);
            if (section.Stream is not null) {
                UpdateActiveCompressedEntries(activeEntries, section.Stream, map, maximumObjects, decodedStreamBudget, limits,
                    () => reportUnreadable(section.StreamObjectNumber), cancellationToken);
                continue;
            }
            // A hybrid stream belongs to its classic section. Apply its compressed
            // entries before that section's direct entries, then let newer sections win.
            if (section.HybridStreamOffset.HasValue) {
                var xrefStream = xrefStreams.FirstOrDefault(item => item.Offset == section.HybridStreamOffset.Value);
                if (xrefStream.Stream is not null)
                    UpdateActiveCompressedEntries(activeEntries, xrefStream.Stream, map, maximumObjects, decodedStreamBudget, limits,
                        () => reportUnreadable(xrefStream.ObjectNumber), cancellationToken);
            }
            for (int i = 0; i < section.Entries.Length; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                activeEntries.Remove(section.Entries[i].ObjectNumber);
            }
        }

        ThrowIfTooManyEntries(maximumObjects);
        bool applied = false;
        if (activeEntries.Count == 0) return false;
#if NET8_0_OR_GREATER
        // Compressed objects usually outnumber the top-level ones the scan found; grow the maps once.
        map.EnsureCapacity(map.Count + activeEntries.Count);
        parsedOffsets.EnsureCapacity(parsedOffsets.Count + activeEntries.Count);
#endif
        var headerMemo = new ObjectStreamHeaderMemo();
        var deferredScan = new DeferredObjectScan();
        foreach (XrefStreamEntry entry in activeEntries.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            scanBudget.CheckTime();
            if (entry.Field1 < 0 ||
                entry.Field1 > int.MaxValue ||
                entry.Field2 < 0 ||
                entry.Field2 > int.MaxValue) {
                reportUnreadable(entry.ObjectNumber);
                continue;
            }

            int objectStreamNumber = (int)entry.Field1;
            int objectStreamIndex = (int)entry.Field2;
            if (TryParseObjectFromObjectStream(map, parsedOffsets, objectStreamNumber, objectStreamIndex, entry.ObjectNumber, text.Length, limits, decodedStreamBudget, out PdfIndirectObject parsed, out int objectStreamOffset, headerMemo, deferredScan, reportRelocated, rejectRelocation, cancellationToken)) {
                // A deferred object passed the complete-syntax scan, so only eagerly parsed objects can be incomplete.
                if (parsed.IsValueBuilt && parsed.Value.HasIncompleteSyntax) reportUnreadable(entry.ObjectNumber);
                map[entry.ObjectNumber] = parsed;
                parsedOffsets[entry.ObjectNumber] = objectStreamOffset;
                applied = true;
            } else reportUnreadable(entry.ObjectNumber);
        }

        return applied;

        void ThrowIfTooManyEntries(int maximum) {
            if (activeEntries.Count > maximum) throw PdfReadLimit.Exceeded(nameof(limits.MaxIndirectObjects), maximum, activeEntries.Count);
        }
    }

    private static void UpdateActiveCompressedEntries(
        Dictionary<int, XrefStreamEntry> activeEntries,
        PdfStream xrefStream,
        Dictionary<int, PdfIndirectObject> map,
        int maximumObjects,
        PdfDecodedStreamBudget decodedStreamBudget,
        PdfReadLimits limits,
        Action reportIncompleteXref,
        System.Threading.CancellationToken cancellationToken) {
        byte[] data = decodedStreamBudget.Decode(xrefStream, map, int.MaxValue, cancellationToken);
#if NET8_0_OR_GREATER
        // Grow once for the entries this stream can add. Rows alone are not a bound (/W [1 0 0] makes every byte a row),
        // so the declared /Size caps the reservation as it does for the entry list.
        int rows = GetXrefRowCount(xrefStream.Dictionary, data.Length);
        int capacity = GetXrefEntryCapacity(xrefStream.Dictionary, limits, rows);
        if (capacity > 0) activeEntries.EnsureCapacity(activeEntries.Count + capacity);
#endif
        // A revision can add objects before it frees older ones, so the caller checks the limit after the whole section.
        // Here the entries stop at twice that, whatever the stream decodes to.
        long maximumEntries = maximumObjects * 2L;
        foreach (XrefStreamEntry entry in ReadXrefStreamEntries(xrefStream.Dictionary, data, reportIncompleteXref, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (entry.Type == 2) {
                activeEntries[entry.ObjectNumber] = entry;
                if (activeEntries.Count > maximumEntries)
                    throw PdfReadLimit.Exceeded(nameof(limits.MaxIndirectObjects), maximumObjects, activeEntries.Count);
            } else {
                activeEntries.Remove(entry.ObjectNumber);
            }
        }
    }

    private static bool ApplyXrefStreamAtOffset(
        Dictionary<int, PdfIndirectObject> map,
        Dictionary<int, int> parsedOffsets,
        PdfByteContentText text,
        int xrefStreamOffset,
        Dictionary<int, PdfIndirectObject?> parsedObjectsByOffset,
        XrefObjectScanBudget scanBudget,
        PdfDecodedStreamBudget decodedStreamBudget,
        Action reportIncompleteXref,
        System.Threading.CancellationToken cancellationToken) {
        if (!parsedObjectsByOffset.TryGetValue(xrefStreamOffset, out PdfIndirectObject? indexed) || indexed is null ||
            !map.TryGetValue(indexed.ObjectNumber, out PdfIndirectObject? entry) ||
            !parsedOffsets.TryGetValue(indexed.ObjectNumber, out int offset) ||
            offset != xrefStreamOffset ||
            IsUnbuiltWithOtherType(entry, "XRef") ||
            entry.Value is not PdfStream targetStream ||
            targetStream.Dictionary.Get<PdfName>("Type")?.Name != "XRef") {
            return false;
        }

        ApplyXrefStreamObjectEntries(map, parsedOffsets, text, targetStream, parsedObjectsByOffset, scanBudget, decodedStreamBudget, reportIncompleteXref, cancellationToken);
        return true;
    }

    private static void ApplyXrefStreamObjectEntries(
        Dictionary<int, PdfIndirectObject> map,
        Dictionary<int, int> parsedOffsets,
        PdfByteContentText text,
        PdfStream xrefStream,
        Dictionary<int, PdfIndirectObject?> parsedObjectsByOffset,
        XrefObjectScanBudget scanBudget,
        PdfDecodedStreamBudget decodedStreamBudget,
        Action reportIncompleteXref,
        System.Threading.CancellationToken cancellationToken) {
        byte[] data = decodedStreamBudget.Decode(xrefStream, map, int.MaxValue, cancellationToken);
        // The rows are read twice instead of kept: a short stream can decode to millions of them.
        foreach (var entry in ReadXrefStreamEntries(xrefStream.Dictionary, data, reportIncompleteXref, cancellationToken)) {
            scanBudget.CheckTime();
            if (entry.Type == 0 &&
                entry.ObjectNumber != 0 &&
                !IsSameStream(map, entry.ObjectNumber, xrefStream)) {
                // Some producers mark the cross-reference stream's own row as free. The stream is
                // structure, not content, and removing it would hide every compressed object it lists.
                // Free rows for any other object, older cross-reference streams included, still apply.
                map.Remove(entry.ObjectNumber);
                parsedOffsets.Remove(entry.ObjectNumber);
            }
        }

        foreach (var entry in ReadXrefStreamEntries(xrefStream.Dictionary, data, static () => { }, cancellationToken)) {
            scanBudget.CheckTime();
            if (entry.Type != 1 ||
                entry.Field1 < 0 ||
                entry.Field1 >= text.Length ||
                entry.Field2 < 0 ||
                entry.Field2 > int.MaxValue) {
                continue;
            }

            int offset = (int)entry.Field1;
            int generation = (int)entry.Field2;
            if (map.TryGetValue(entry.ObjectNumber, out PdfIndirectObject? existing) &&
                existing.Value is PdfStream existingStream &&
                existingStream.Dictionary.Get<PdfName>("Type")?.Name == "XRef" &&
                parsedOffsets.TryGetValue(entry.ObjectNumber, out int existingOffset) &&
                existingOffset == offset) {
                // Preserve the already-decoded active xref stream instance. Re-parsing its
                // self-entry would replace the budget cache key and charge the same stream again.
                continue;
            }
            if (!parsedObjectsByOffset.TryGetValue(offset, out PdfIndirectObject? parsed)) {
                parsed = TryParseIndirectObjectAt(text, offset, map, scanBudget, out PdfIndirectObject candidate, cancellationToken)
                    ? candidate
                    : null;
                parsedObjectsByOffset[offset] = parsed;
            }

            if (parsed is not null &&
                parsed.ObjectNumber == entry.ObjectNumber &&
                parsed.Generation == generation) {
                map[entry.ObjectNumber] = parsed;
                parsedOffsets[entry.ObjectNumber] = offset;
            }
        }

        // Type 2 entries are applied in one dedicated pass after any Standard Security
        // decryption has replaced encrypted object streams in the active object map.
    }

    private static bool IsSameStream(Dictionary<int, PdfIndirectObject> map, int objectNumber, PdfStream xrefStream) =>
        map.TryGetValue(objectNumber, out PdfIndirectObject? existing) &&
        !IsUnbuiltWithOtherType(existing, "XRef") &&
        ReferenceEquals(existing.Value, xrefStream);

    private static bool TryGetLatestStartXrefOffset(PdfByteContentText text, out int offset,
        System.Threading.CancellationToken cancellationToken = default) {
        offset = 0;
        int startXrefIndex = LastIndexOfTrailerMarker(text, "startxref", ignoreCase: false, cancellationToken);
        if (startXrefIndex < 0) {
            return false;
        }

        int index = startXrefIndex + "startxref".Length;
        while (index < text.Length && char.IsWhiteSpace(text[index])) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            index++;
        }

        long value = 0;
        int firstDigit = index;
        while (index < text.Length && char.IsDigit(text[index])) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            value = (value * 10) + (text[index] - '0');
            if (value > int.MaxValue) {
                return false;
            }

            index++;
        }

        if (index == firstDigit) {
            return false;
        }

        offset = (int)value;
        return true;
    }

    private static bool TryParseIndirectObjectAt(PdfByteContentText text, int offset, Dictionary<int, PdfIndirectObject> map, XrefObjectScanBudget scanBudget, out PdfIndirectObject parsed,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        parsed = null!;
        if (offset < 0 || offset >= text.Length) {
            return false;
        }

        int scanLimit = (int)Math.Min(
            (long)text.Length,
            (long)offset + scanBudget.MaximumPerObject);
        int chargedThrough = offset;
        void ChargeThrough(int scannedThrough) {
            int bounded = Math.Max(offset, Math.Min(scanLimit, scannedThrough));
            scanBudget.Charge(bounded - chargedThrough);
            chargedThrough = Math.Max(chargedThrough, bounded);
        }
        if (!TryReadIndirectObjectHeaderAt(text, offset, scanLimit, out IndirectObjectHeader header, cancellationToken: cancellationToken)) {
            ChargeThrough(Math.Min(scanLimit, offset + 128));
            return false;
        }

        int id = header.ObjectNumber;
        int gen = header.Generation;
        int start = header.Index;
        int bodyStart = header.Index + header.Length;
        int valueStart = bodyStart;
        while (valueStart < scanLimit && char.IsWhiteSpace(text[valueStart])) {
            if ((valueStart & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            valueStart++;
        }

        if (valueStart + 1 < scanLimit && text[valueStart] == '<' && text[valueStart + 1] == '<') {
            int dictStart = valueStart;
            int dictEnd = FindDictEnd(text, dictStart, scanLimit, cancellationToken);
            ChargeThrough(dictEnd > dictStart ? dictEnd + 2 : scanLimit);
            if (dictEnd > dictStart) {
                int dictTextStart = dictStart + 2;
                int dictTextLength = SafeSliceLength(text.Length, ref dictTextStart, dictEnd - (dictStart + 2), 1_000_000);
                PdfDictionary? dict;
                try { dict = ParseDictionary(text, dictTextStart, dictTextLength, null, true, cancellationToken); }
                catch (Exception ex) when (ex is not OutOfMemoryException and not OperationCanceledException) { dict = null; }
                if (dict is null) {
                    return false;
                }

                int streamKw = dictEnd;
                while (streamKw < scanLimit && char.IsWhiteSpace(text[streamKw])) {
                    if ((streamKw & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                    streamKw++;
                }

                bool hasStream = streamKw + 6 <= scanLimit &&
                    MatchesAt(text, streamKw, "stream") &&
                    HasKeywordBoundary(text, streamKw + 6, bodyStart, scanLimit);
                if (hasStream) {
                    int dataStart = SkipEOL(text, streamKw + 6, scanLimit);
                    int byteLen = -1;
                    TryGetResolvedLength(dict, map, out byteLen);
                    if (byteLen < 0) {
                        int fallbackEnd = FindObjectEnd(text, start, maximumIndex: scanLimit, cancellationToken: cancellationToken);
                        ChargeThrough(fallbackEnd > start ? fallbackEnd : scanLimit);
                        if (fallbackEnd < 0) {
                            return false;
                        }

                        int endStream = IndexOfKeywordCancellable(text, "endstream", dataStart, fallbackEnd, cancellationToken);
                        if (endStream > dataStart) byteLen = endStream - dataStart;
                    }

                    if (byteLen >= 0 && dataStart >= 0 && dataStart <= text.Length - byteLen) {
                        PdfStream stream = text.CreateStream(dict, dataStart, byteLen, retainSourceSlices: false, cancellationToken);
                        parsed = new PdfIndirectObject(id, gen, stream);
                        return true;
                    }
                }

                parsed = new PdfIndirectObject(id, gen, dict);
                return true;
            }
        }

        int end = FindObjectEnd(text, start, maximumIndex: scanLimit, cancellationToken: cancellationToken);
        ChargeThrough(end > start ? end : scanLimit);
        if (end < 0) {
            return false;
        }

        int bodyEnd = end;
        if (bodyEnd - 6 >= bodyStart && MatchesAt(text, bodyEnd - 6, "endobj")) {
            bodyEnd -= 6;
        }

        int bodyWindowStart = bodyStart;
        int bodyLength = SafeTrimmedSliceLength(text, ref bodyWindowStart, bodyEnd - bodyStart, 1_000_000, cancellationToken);
        var topLevelObject = ParseTopLevelObject(text, bodyWindowStart, bodyLength, null, true, cancellationToken);
        if (topLevelObject is null) {
            return false;
        }

        parsed = new PdfIndirectObject(id, gen, topLevelObject);
        return true;
    }

    private static bool TryParseObjectFromObjectStream(
        Dictionary<int, PdfIndirectObject> map,
        Dictionary<int, int> parsedOffsets,
        int objectStreamNumber,
        int objectStreamIndex,
        int expectedObjectNumber,
        int sourceLength,
        PdfReadLimits limits,
        PdfDecodedStreamBudget decodedStreamBudget,
        out PdfIndirectObject parsed,
        out int objectStreamOffset,
        ObjectStreamHeaderMemo? headerMemo = null,
        DeferredObjectScan? deferredScan = null,
        Action<int>? reportRelocated = null,
        bool rejectRelocation = false,
        System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        parsed = null!;
        objectStreamOffset = int.MaxValue;
        if (!map.TryGetValue(objectStreamNumber, out var objectStreamIndirect)) return false;
        PdfStream objectStream;
        byte[] data;
        int n;
        int first;
        List<(int Obj, int Off)>? pairs;
        ObjectStreamHeaderMemo.ResolvedObjectStream? resolved = null;
        if (headerMemo is not null && headerMemo.TryGetResolved(objectStreamNumber, objectStreamIndirect, out resolved)) {
            // The validated header, layout and decoded bytes of an object stream do not change during the load, so the
            // stream's other entries reuse them without decoding or hashing the stream again.
            objectStream = resolved.Stream;
            data = resolved.Data;
            n = resolved.ObjectCount;
            first = resolved.FirstObjectOffset;
            pairs = resolved.Pairs;
            if (objectStreamIndex < 0 || objectStreamIndex >= n) return false;
        } else {
            // Every entry that points at an unreadable object stream would otherwise read its header again.
            if (headerMemo is not null && headerMemo.IsUnreadable(objectStreamNumber, objectStreamIndirect)) return false;
            if (objectStreamIndirect.Value is not PdfStream stream ||
                stream.Dictionary.Get<PdfName>("Type")?.Name != "ObjStm") {
                headerMemo?.SetUnreadable(objectStreamNumber, objectStreamIndirect);
                return false;
            }

            objectStream = stream;
            data = decodedStreamBudget.Decode(objectStream, map, int.MaxValue, cancellationToken);
            if (!TryReadObjectStreamLayout(objectStream.Dictionary, sourceLength, sourceLength + decodedStreamBudget.UsedBytes, data.Length, limits, out n, out first)) {
                headerMemo?.SetUnreadable(objectStreamNumber, objectStreamIndirect);
                return false;
            }
            if (objectStreamIndex < 0 || objectStreamIndex >= n) return false;

            pairs = headerMemo?.TryGet(objectStream, data, n, first);
            if (pairs is null) {
                pairs = ParsePairs(data, first, n, out bool completeHeader, cancellationToken);
                if (!completeHeader) {
                    headerMemo?.SetUnreadable(objectStreamNumber, objectStreamIndirect);
                    return false;
                }
                headerMemo?.Add(objectStream, data, n, first, pairs);
            }
            resolved = headerMemo?.SetResolved(objectStreamNumber, objectStreamIndirect, objectStream, data, n, first, pairs);
        }
        bool relocated = false;
        if (pairs[objectStreamIndex].Obj != expectedObjectNumber) {
            // The object stream header, not the cross-reference index, names each object (ISO 32000-2 7.5.7). Some
            // writers store indexes above 65,535 in a two-byte field, so they wrap; lenient reading locates the object
            // by its number in the header instead, and reports it once the object is accepted. Strict parsing rejects
            // the mismatch as soon as it is found.
            if (reportRelocated is null) return false;
            if (rejectRelocation) {
                reportRelocated(expectedObjectNumber);
                return false;
            }

            if (!TryFindObjectStreamIndex(pairs, expectedObjectNumber, headerMemo, out objectStreamIndex)) return false;

            relocated = true;
        }

        int start = first + pairs[objectStreamIndex].Off;
        int end = (objectStreamIndex + 1 < n) ? first + pairs[objectStreamIndex + 1].Off : data.Length;
        if (start < first || end > data.Length || end <= start) {
            return false;
        }

        objectStreamOffset = parsedOffsets.TryGetValue(objectStreamNumber, out int streamOffset) ? streamOffset : int.MaxValue;
        if (deferredScan is not null &&
            TryScanDeferrableObject(data, start, end - start, limits, deferredScan, out PdfDeferredObjectSummary summary, cancellationToken)) {
            parsed = new PdfIndirectObject(expectedObjectNumber, 0, (resolved is not null ? headerMemo!.GetDeferredSource(resolved, limits) : null) ?? new PdfDeferredObjectSource(data, limits), summary);
            if (relocated) reportRelocated!(expectedObjectNumber);
            return true;
        }

        var parsedObject = ParseTopLevelObject(
            data,
            start,
            end - start,
            limits,
            trackEncodedStringSourceSpans: false,
            cancellationToken);
        if (parsedObject is null) {
            objectStreamOffset = int.MaxValue;
            return false;
        }

        parsed = new PdfIndirectObject(expectedObjectNumber, 0, parsedObject);
        if (relocated) reportRelocated!(expectedObjectNumber);
        return true;
    }

    private static bool TryFindObjectStreamIndex(
        List<(int Obj, int Off)> pairs,
        int objectNumber,
        ObjectStreamHeaderMemo? headerMemo,
        out int index) {
        Dictionary<int, int> indexes = headerMemo?.GetIndexes(pairs) ?? ObjectStreamHeaderMemo.CreateIndexes(pairs);
        return indexes.TryGetValue(objectNumber, out index);
    }

    // Complete object-stream headers are retained only while this load applies compressed xref entries,
    // so entries that alternate between object streams parse each header once.
    private sealed class ObjectStreamHeaderMemo {
        private readonly Dictionary<PdfStream, (byte[] Data, int ObjectCount, int FirstObjectOffset, List<(int Obj, int Off)> Pairs)> _headers = new();
        private readonly Dictionary<List<(int Obj, int Off)>, Dictionary<int, int>> _indexes = new();

        // Built only when a cross-reference index disagrees with the header, then shared by that stream's other entries.
        internal Dictionary<int, int> GetIndexes(List<(int Obj, int Off)> pairs) {
            if (!_indexes.TryGetValue(pairs, out Dictionary<int, int>? indexes)) {
                indexes = CreateIndexes(pairs);
                _indexes[pairs] = indexes;
            }

            return indexes;
        }

        // ParsePairs rejects repeated object numbers, so each number has one index.
        internal static Dictionary<int, int> CreateIndexes(List<(int Obj, int Off)> pairs) {
            var indexes = new Dictionary<int, int>(pairs.Count);
            for (int index = 0; index < pairs.Count; index++) indexes[pairs[index].Obj] = index;
            return indexes;
        }

        internal List<(int Obj, int Off)>? TryGet(PdfStream stream, byte[] data, int objectCount, int firstObjectOffset) =>
            _headers.TryGetValue(stream, out var header) &&
            ReferenceEquals(header.Data, data) &&
            header.ObjectCount == objectCount &&
            header.FirstObjectOffset == firstObjectOffset
                ? header.Pairs
                : null;

        internal void Add(PdfStream stream, byte[] data, int objectCount, int firstObjectOffset, List<(int Obj, int Off)> pairs) =>
            _headers[stream] = (data, objectCount, firstObjectOffset, pairs);

        private readonly Dictionary<PdfStream, PdfDeferredObjectSource> _deferredSources = new();
        // Resolved object streams by object number. Entries of one stream are not always consecutive, and an integer key
        // avoids hashing the stream object again for every compressed entry.
        private readonly Dictionary<int, ResolvedObjectStream> _resolved = new();

        internal sealed class ResolvedObjectStream {
            internal ResolvedObjectStream(PdfIndirectObject indirect, PdfStream stream, byte[] data,
                int objectCount, int firstObjectOffset, List<(int Obj, int Off)> pairs) {
                Indirect = indirect;
                Stream = stream;
                Data = data;
                ObjectCount = objectCount;
                FirstObjectOffset = firstObjectOffset;
                Pairs = pairs;
            }

            internal PdfIndirectObject Indirect { get; }
            internal PdfStream Stream { get; }
            internal byte[] Data { get; }
            internal int ObjectCount { get; }
            internal int FirstObjectOffset { get; }
            internal List<(int Obj, int Off)> Pairs { get; }
            internal PdfDeferredObjectSource? DeferredSource { get; set; }
        }

        private readonly Dictionary<int, PdfIndirectObject> _unreadable = new();

        internal bool IsUnreadable(int objectNumber, PdfIndirectObject indirect) =>
            _unreadable.TryGetValue(objectNumber, out PdfIndirectObject? unreadable) && ReferenceEquals(unreadable, indirect);

        internal void SetUnreadable(int objectNumber, PdfIndirectObject indirect) => _unreadable[objectNumber] = indirect;

        // Answers only for the exact map entry that was resolved, so a replaced object is resolved again.
        internal bool TryGetResolved(int objectNumber, PdfIndirectObject indirect, out ResolvedObjectStream resolved) =>
            _resolved.TryGetValue(objectNumber, out resolved!) && ReferenceEquals(resolved.Indirect, indirect);

        internal ResolvedObjectStream SetResolved(int objectNumber, PdfIndirectObject indirect, PdfStream stream, byte[] data,
            int objectCount, int firstObjectOffset, List<(int Obj, int Off)> pairs) {
            var resolved = new ResolvedObjectStream(indirect, stream, data, objectCount, firstObjectOffset, pairs);
            _resolved[objectNumber] = resolved;
            return resolved;
        }

        // Same source as GetDeferredSource returns for the resolved stream and its bytes.
        internal PdfDeferredObjectSource GetDeferredSource(ResolvedObjectStream resolved, PdfReadLimits limits) =>
            resolved.DeferredSource ??= GetDeferredSource(resolved.Stream, resolved.Data, limits);

        // Deferred objects of one object stream share its decoded bytes through a single source.
        internal PdfDeferredObjectSource GetDeferredSource(PdfStream stream, byte[] data, PdfReadLimits limits) {
            if (!_deferredSources.TryGetValue(stream, out PdfDeferredObjectSource? source) || !source.Holds(data)) {
                source = new PdfDeferredObjectSource(data, limits);
                _deferredSources[stream] = source;
            }
            return source;
        }
    }

    // A declared /Size sizes entry collections up front; hostile values fall back to growth.
    // Presizing before the stream is decoded is capped so a declared /Size cannot force a large allocation.
    private const int UndecodedXrefPresizeLimit = 4096;

    private static int GetXrefEntryCapacity(PdfDictionary dictionary, PdfReadLimits limits, int maximumRows) {
        const int MaximumPresizedEntries = 1 << 20;
        double size = dictionary.Get<PdfNumber>("Size")?.Value ?? 0D;
        if (!(size > 0D && size <= Math.Min(limits.MaxIndirectObjects, MaximumPresizedEntries))) return 0;
        return Math.Min((int)size, Math.Max(0, maximumRows));
    }

    private static int GetXrefRowCount(PdfDictionary dictionary, int decodedLength) {
        if (dictionary.Get<PdfArray>("W") is not { } widths) return 0;
        long rowWidth = 0;
        foreach (var item in widths.Items) {
            if (item is not PdfNumber width || width.Value < 0 || width.Value > 8) return 0;
            rowWidth += (long)width.Value;
        }
        return rowWidth <= 0 ? 0 : (int)Math.Min(int.MaxValue, decodedLength / rowWidth);
    }

    private readonly struct XrefStreamEntry {
        public XrefStreamEntry(int objectNumber, long type, long field1, long field2) {
            ObjectNumber = objectNumber;
            Type = type;
            Field1 = field1;
            Field2 = field2;
        }

        public int ObjectNumber { get; }
        public long Type { get; }
        public long Field1 { get; }
        public long Field2 { get; }
    }

    private static void SortXrefStreams(
        List<(int ObjectNumber, int Offset, PdfStream Stream)> streams,
        System.Threading.CancellationToken cancellationToken) {
        try {
            streams.Sort((left, right) => {
                cancellationToken.ThrowIfCancellationRequested();
                return left.Offset.CompareTo(right.Offset);
            });
        } catch (InvalidOperationException error) when (error.InnerException is OperationCanceledException) {
            throw error.InnerException!;
        }
        cancellationToken.ThrowIfCancellationRequested();
    }

    private static bool IsWhiteSpaceRange(PdfByteContentText text, int start, int end) {
        for (int index = start; index < end; index++) {
            if (!char.IsWhiteSpace(text[index])) return false;
        }
        return true;
    }

    private readonly struct ClassicXrefSection {
        internal ClassicXrefSection(bool parsed, (int ObjectNumber, int Offset, int Generation, bool InUse)[] entries, int? previousOffset, string trailerRaw, int? xrefStreamOffset) {
            Parsed = parsed;
            Entries = entries;
            PreviousOffset = previousOffset;
            TrailerRaw = trailerRaw;
            XrefStreamOffset = xrefStreamOffset;
        }

        internal bool Parsed { get; }
        internal (int ObjectNumber, int Offset, int Generation, bool InUse)[] Entries { get; }
        internal int? PreviousOffset { get; }
        internal string TrailerRaw { get; }
        internal int? XrefStreamOffset { get; }
    }

    /// <summary>
    /// Shares parsed classic xref sections among the validation, recovery, trailer and revision passes of one
    /// object parse. The memo is scoped to that parse's bytes and thread, so no result outlives the parse.
    /// </summary>
    private sealed class ClassicXrefSectionMemo : IDisposable {
        [ThreadStatic] private static ClassicXrefSectionMemo? _current;
        private readonly ClassicXrefSectionMemo? _previous;
        private readonly Dictionary<(int Offset, bool RequireComplete), ClassicXrefSection> _sections = new();
        private long _trailerCharacters;

        private ClassicXrefSectionMemo(object source, ClassicXrefSectionMemo? previous) {
            Source = source;
            _previous = previous;
        }

        internal static ClassicXrefSectionMemo? Current => _current;

        internal object Source { get; }

        internal static ClassicXrefSectionMemo Enter(PdfByteContentText text) => _current = new ClassicXrefSectionMemo(text.Source, _current);

        internal bool TryGet(int offset, bool requireComplete, out ClassicXrefSection section) =>
            _sections.TryGetValue((offset, requireComplete), out section);

        internal void Add(int offset, bool requireComplete, ClassicXrefSection section) =>
            _sections[(offset, requireComplete)] = section;

        // Trailers of real sections do not overlap, so together they are no longer than the file. Allowing twice that covers
        // sections read in both modes and keeps a long chain of trailers nested in each other from being copied each time.
        internal bool TryRetainTrailer(int characters, int sourceLength) => (_trailerCharacters += characters) <= 2L * sourceLength;

        public void Dispose() {
            if (ReferenceEquals(_current, this)) _current = _previous;
        }
    }
}
