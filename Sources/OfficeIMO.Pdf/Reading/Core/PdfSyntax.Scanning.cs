namespace OfficeIMO.Pdf;

internal static partial class PdfSyntax {
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<object, CommentLineEndIndex>
        CommentLineEnds = new System.Runtime.CompilerServices.ConditionalWeakTable<object, CommentLineEndIndex>();
    private static int FindObjectEnd(
        PdfByteContentText text,
        int start,
        IReadOnlyDictionary<(int ObjectNumber, int Generation), int>? declaredLengthValues = null,
        PdfReadLimits? limits = null,
        int? maximumIndex = null,
        IReadOnlyDictionary<int, PdfDictionary>? preparsedDictionaries = null,
        int? objectBodyStart = null,
        System.Threading.CancellationToken cancellationToken = default) =>
        FindObjectEnd(text, start, out _, declaredLengthValues, limits, maximumIndex, preparsedDictionaries, objectBodyStart, cancellationToken);

    private static int FindObjectEnd(
        PdfByteContentText text,
        int start,
        out int rawStreamBytes,
        IReadOnlyDictionary<(int ObjectNumber, int Generation), int>? declaredLengthValues = null,
        PdfReadLimits? limits = null,
        int? maximumIndex = null,
        IReadOnlyDictionary<int, PdfDictionary>? preparsedDictionaries = null,
        int? objectBodyStart = null,
        System.Threading.CancellationToken cancellationToken = default) {
        rawStreamBytes = 0;
        int limit = Math.Min(text.Length, maximumIndex ?? text.Length);
        int searchFrom = start;
        while (searchFrom >= 0 && searchFrom < limit) {
            cancellationToken.ThrowIfCancellationRequested();
            int boundaryIndex = IndexOfStreamOrEndObjectOutsideLiteralString(
                text,
                searchFrom,
                limit,
                out bool isStream,
                cancellationToken);
            if (boundaryIndex < 0) {
                return -1;
            }

            if (!isStream) {
                return boundaryIndex + 6;
            }

            int streamIdx = boundaryIndex;
            int afterStream = SkipEOL(text, streamIdx + 6, limit);
            if (TryFindDeclaredStreamObjectEnd(
                    text,
                    start,
                    streamIdx,
                    afterStream,
                    declaredLengthValues,
                    limits,
                    limit,
                    preparsedDictionaries,
                    objectBodyStart,
                    out int declaredObjectEnd,
                    out int declaredStreamBytes,
                    cancellationToken)) {
                rawStreamBytes = declaredStreamBytes;
                return declaredObjectEnd;
            }

            int endStreamSearchFrom = afterStream;
            while (endStreamSearchFrom < limit) {
                cancellationToken.ThrowIfCancellationRequested();
                int endStreamIdx = IndexOfKeywordCancellable(text, "endstream", endStreamSearchFrom, limit, cancellationToken);
                if (endStreamIdx < 0) {
                    return -1;
                }

                // Without a trustworthy inline /Length, a later object header is the
                // safest recovery boundary. Otherwise a malformed stream can consume a
                // complete following object through that object's endstream/endobj pair.
                if (ContainsIndirectObjectHeader(text, endStreamSearchFrom, endStreamIdx, cancellationToken)) {
                    return -1;
                }

                int nextToken = SkipWhitespaceAndComments(text, endStreamIdx + 9, limit, cancellationToken);
                if (IsKeywordAt(text, "endobj", nextToken, limit)) {
                    rawStreamBytes = Math.Max(0, endStreamIdx - afterStream);
                    return nextToken + 6;
                }

                if (IsIndirectObjectHeaderAt(text, nextToken, cancellationToken)) {
                    return -1;
                }

                // Binary stream data may contain the bytes "endstream". Only a
                // structurally bounded delimiter is accepted.
                endStreamSearchFrom = endStreamIdx + 9;
            }

            // The stream keyword ends the input (or the search window), so no endstream can follow.
            return -1;
        }

        return -1;
    }

    /// <summary>
    /// Finds the first structural stream or end-object token in one pass. Searching for
    /// each token independently makes ordinary non-stream objects scan the remainder of
    /// the file for a later stream before accepting their nearby endobj boundary.
    /// </summary>
    private static int IndexOfStreamOrEndObjectOutsideLiteralString(
        PdfByteContentText text,
        int start,
        int limit,
        out bool isStream,
        System.Threading.CancellationToken cancellationToken = default) {
        if (!text.TryGetWholeArray(out byte[]? array)) {
            return IndexOfStreamOrEndObjectOutsideLiteralString<PdfByteContentText>(text, start, limit, out isStream, cancellationToken);
        }

        var bytes = new PdfByteArrayContentText(array!);
#if NET8_0_OR_GREATER
        if (TryFindNearbyStreamOrEndObject(bytes, array!, start, limit, out int nearby, out isStream)) return nearby;
#endif
        // This loop reads every byte of the file once; array input is scanned without the other inputs' checks.
        return IndexOfStreamOrEndObjectOutsideLiteralString(bytes, start, limit, out isStream, cancellationToken);
    }

#if NET8_0_OR_GREATER
    // Most objects are short and hold no literal string before their first stream or endobj, so that keyword is the
    // boundary. A parenthesis before it, or a keyword that is only part of a longer word, is left to the full scan.
    private static bool TryFindNearbyStreamOrEndObject(PdfByteArrayContentText text, byte[] array, int start, int limit,
        out int index, out bool isStream) {
        const int Window = 1024;
        index = -1;
        isStream = false;
        if (start < 0 || limit > array.Length || start >= limit) return false;
        ReadOnlySpan<byte> window = array.AsSpan(start, Math.Min(Window, limit - start));
        int found = window.IndexOf("endobj"u8);
        if (found >= 0) window = window.Slice(0, found);
        int stream = window.IndexOf("stream"u8);
        if (stream >= 0) {
            found = stream;
            window = window.Slice(0, stream);
        }
        if (found < 0 || window.Contains((byte)'(') ||
            !HasKeywordBoundary(text, start + found - 1, start, limit) ||
            !HasKeywordBoundary(text, start + found + 6, start, limit)) return false;
        index = start + found;
        isStream = stream >= 0;
        return true;
    }
#endif

    private static int IndexOfStreamOrEndObjectOutsideLiteralString<TText>(
        TText text,
        int start,
        int limit,
        out bool isStream,
        System.Threading.CancellationToken cancellationToken) where TText : struct, IPdfContentText {
        if (start < 0) start = 0;
        if (limit > text.Length) limit = text.Length;

        int literalDepth = 0;
        bool escaped = false, inComment = false;
        for (int i = start; i < limit; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            char c = text[i];
            if (literalDepth > 0) {
                if (escaped) {
                    escaped = false;
                    continue;
                }

                if (c == '\\') {
                    escaped = true;
                    continue;
                }

                if (c == '(') {
                    literalDepth++;
                    continue;
                }

                if (c == ')') {
                    literalDepth--;
                }

                continue;
            }

            if (c == '%') inComment = true;
            else if (c is '\r' or '\n') inComment = false;
            if (c == '(') {
                literalDepth = 1;
                continue;
            }

            if (c == 's' &&
                i + 6 <= limit &&
                MatchesAt(text, i, "stream") &&
                HasKeywordBoundary(text, i - 1, start, limit) &&
                HasKeywordBoundary(text, i + 6, start, limit)) {
                isStream = true;
                return i;
            }

            if (c == 'e' &&
                i + 6 <= limit &&
                MatchesAt(text, i, "endobj") &&
                (HasKeywordBoundary(text, i - 1, start, limit) || !inComment && IsNumberBeforeObjectEnd(text, i, start, "endobj")) &&
                HasKeywordBoundary(text, i + 6, start, limit)) {
                isStream = false;
                return i;
            }
        }

        isStream = false;
        return -1;
    }

    private static int SkipWhitespaceAndComments(string text, int index, int limit,
        System.Threading.CancellationToken cancellationToken = default) =>
        SkipWhitespaceAndComments(new PdfStringContentText(text), index, limit, cancellationToken);

    private static int SkipWhitespaceAndComments<TText>(TText text, int index, int limit,
        System.Threading.CancellationToken cancellationToken) where TText : struct, IPdfContentText {
        while (index < limit) {
            while (index < limit && char.IsWhiteSpace(text[index])) {
                if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                index++;
            }

            if (index >= limit || text[index] != '%') {
                return index;
            }

            while (index < limit && text[index] != '\r' && text[index] != '\n') {
                if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                index++;
            }
        }

        return index;
    }

    private static bool IsKeywordAt<TText>(TText text, string keyword, int index, int limit) where TText : struct, IPdfContentText =>
        index >= 0 &&
        index + keyword.Length <= limit &&
        MatchesAt(text, index, keyword) &&
        HasKeywordBoundary(text, index - 1, 0, limit) &&
        HasKeywordBoundary(text, index + keyword.Length, 0, limit);

    private static bool TryFindDeclaredStreamObjectEnd(
        PdfByteContentText text,
        int objectStart,
        int streamIndex,
        int dataStart,
        IReadOnlyDictionary<(int ObjectNumber, int Generation), int>? declaredLengthValues,
        PdfReadLimits? limits,
        int limit,
        IReadOnlyDictionary<int, PdfDictionary>? preparsedDictionaries,
        int? objectBodyStart,
        out int objectEnd,
        out int byteLength,
        System.Threading.CancellationToken cancellationToken) {
        objectEnd = -1;
        byteLength = 0;
        cancellationToken.ThrowIfCancellationRequested();
        int dictionaryStart = text.IndexOf("<<", objectStart, streamIndex - objectStart);
        if (dictionaryStart < 0) {
            return false;
        }

        int dictionaryEnd = FindDictEnd(text, dictionaryStart, streamIndex, cancellationToken);
        if (dictionaryEnd < 0) {
            return false;
        }

        int dictionaryCharacters = dictionaryEnd - dictionaryStart - 2;
        int maximumDictionaryCharacters = limits?.MaxObjectCharacters ?? PdfReadLimits.DefaultMaxObjectCharacters;
        if (dictionaryCharacters > maximumDictionaryCharacters) {
            if (limits != null) {
                throw PdfReadLimit.Exceeded(
                    nameof(PdfReadLimits.MaxObjectCharacters),
                    maximumDictionaryCharacters,
                    dictionaryCharacters);
            }
            return false;
        }

        PdfDictionary? dictionary = null;
        if (objectBodyStart is int bodyStart &&
            dictionaryStart == SkipWhitespaceAndComments(text, bodyStart, streamIndex, cancellationToken) &&
            preparsedDictionaries is not null) {
            preparsedDictionaries.TryGetValue(objectStart, out dictionary);
        }

        if (dictionary is null) {
            try {
                dictionary = limits == null
                    ? ParseDictionary(text, dictionaryStart + 2, dictionaryCharacters, cancellationToken: cancellationToken)
                    : ParseDictionary(text, dictionaryStart + 2, dictionaryCharacters, limits, cancellationToken: cancellationToken);
            } catch (Exception exception) when (exception is not OutOfMemoryException and not OperationCanceledException) {
                return false;
            }
        }

        if (!TryResolveDeclaredStreamLength(dictionary, declaredLengthValues, out byteLength)) {
            return false;
        }

        if (!TryGetDeclaredEndStreamIndex(text, dataStart, byteLength, limit, out int endStream)) {
            return false;
        }

        int endObject = SkipWhitespaceAndComments(text, endStream + 9, limit, cancellationToken);
        if (!IsKeywordAt(text, "endobj", endObject, limit)) {
            return false;
        }

        objectEnd = endObject + 6;
        return true;
    }

    private static bool TryResolveDeclaredStreamLength(
        PdfDictionary dictionary,
        IReadOnlyDictionary<(int ObjectNumber, int Generation), int>? declaredLengthValues,
        out int byteLength) {
        byteLength = -1;
        if (dictionary.Get<PdfNumber>("Length") is PdfNumber directLength) {
            return TryNormalizeStreamLength(directLength.Value, out byteLength);
        }

        if (dictionary.Get<PdfReference>("Length") is not PdfReference lengthReference ||
            declaredLengthValues == null ||
            !declaredLengthValues.TryGetValue(
                (lengthReference.ObjectNumber, lengthReference.Generation),
                out int declaredLength)) {
            return false;
        }

        byteLength = declaredLength;
        return byteLength >= 0;
    }

    private static Dictionary<(int ObjectNumber, int Generation), int> BuildDeclaredLengthValueIndex(
        PdfByteContentText text,
        IReadOnlyList<IndirectObjectHeader> objectMatches,
        System.Diagnostics.Stopwatch parseTimer,
        PdfReadLimits limits,
        out Dictionary<int, PdfDictionary> preparsedDictionaries,
        out (int Start, int End)[] dictionaryBounds,
        System.Threading.CancellationToken cancellationToken) {
        var streamRanges = new List<(int Start, int End)>();
        var knownStreamRanges = new HashSet<(int Start, int End)>();
        preparsedDictionaries = new Dictionary<int, PdfDictionary>(Math.Min(objectMatches.Count, 32));
        dictionaryBounds = new (int, int)[objectMatches.Count];
        DiscoverDeclaredStreamRanges(
            text,
            objectMatches,
            streamRanges,
            knownStreamRanges,
            preparsedDictionaries,
            dictionaryBounds,
            declaredLengthValues: null,
            parseTimer,
            limits,
            cancellationToken);

        // Direct stream lengths are already bounded by the first pass. Only an
        // indirect /Length can need scalar-object discovery and further passes.
        bool hasIndirectLength = false;
        foreach (PdfDictionary dictionary in preparsedDictionaries.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (dictionary.Get<PdfReference>("Length") is not null) {
                hasIndirectLength = true;
                break;
            }
        }

        if (!hasIndirectLength) {
            return new Dictionary<(int ObjectNumber, int Generation), int>();
        }

        Dictionary<(int ObjectNumber, int Generation), int> values =
            BuildScalarObjectIndex(text, objectMatches, streamRanges, parseTimer, limits, cancellationToken);

        // A later indirect-length stream can hide scalar-looking bytes that initially
        // appear to be objects. Iterate to a timed fixed point: every successful pass
        // expands the covered stream ranges, whose identities are bounded by the
        // already-enforced indirect-object budget.
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            ThrowIfParsingTimeExceeded(parseTimer, limits);
            bool coverageChanged = DiscoverDeclaredStreamRanges(
                text,
                objectMatches,
                streamRanges,
                knownStreamRanges,
                preparsedDictionaries,
                dictionaryBounds,
                values,
                parseTimer,
                limits,
                cancellationToken);
            if (!coverageChanged) {
                return values;
            }

            values = BuildScalarObjectIndex(
                text,
                objectMatches,
                streamRanges,
                parseTimer,
                limits,
                cancellationToken);
        }
    }

    private static bool DiscoverDeclaredStreamRanges(
        PdfByteContentText text,
        IReadOnlyList<IndirectObjectHeader> objectMatches,
        List<(int Start, int End)> streamRanges,
        HashSet<(int Start, int End)> knownStreamRanges,
        Dictionary<int, PdfDictionary> preparsedDictionaries,
        (int Start, int End)[] dictionaryBounds,
        IReadOnlyDictionary<(int ObjectNumber, int Generation), int>? declaredLengthValues,
        System.Diagnostics.Stopwatch parseTimer,
        PdfReadLimits limits,
        System.Threading.CancellationToken cancellationToken) {
        var discoveredRanges = new List<(int Start, int End)>();
        for (int i = 0; i < objectMatches.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if ((i & 127) == 0) {
                ThrowIfParsingTimeExceeded(parseTimer, limits);
            }

            var match = objectMatches[i];
            if (IsInsideStreamRange(match.Index, streamRanges) ||
                IsInsideStreamRange(match.Index, discoveredRanges) ||
                !TryReadDeclaredStreamRange(
                    text,
                    match.Index,
                    match.Index + match.Length,
                    ref dictionaryBounds[i],
                    preparsedDictionaries,
                    declaredLengthValues,
                    limits,
                    out (int Start, int End) streamRange,
                    cancellationToken) ||
                !knownStreamRanges.Add(streamRange)) {
                continue;
            }

            AddOrderedStreamRange(discoveredRanges, streamRange);
        }

        return MergeStreamRanges(streamRanges, discoveredRanges, cancellationToken);
    }

    private static bool TryReadDeclaredStreamRange(
        PdfByteContentText text,
        int objectIndex,
        int bodyStart,
        ref (int Start, int End) dictionaryBounds,
        Dictionary<int, PdfDictionary> preparsedDictionaries,
        IReadOnlyDictionary<(int ObjectNumber, int Generation), int>? declaredLengthValues,
        PdfReadLimits limits,
        out (int Start, int End) streamRange,
        System.Threading.CancellationToken cancellationToken) {
        streamRange = default;
        (int dictionaryStart, int dictionaryEnd) = dictionaryBounds;
        if (dictionaryEnd == 0) {
            dictionaryStart = SkipWhitespaceAndComments(text, bodyStart, text.Length, cancellationToken);
            if (dictionaryStart + 1 >= text.Length ||
                text[dictionaryStart] != '<' ||
                text[dictionaryStart + 1] != '<') {
                return false;
            }

            dictionaryEnd = FindDictEnd(text, dictionaryStart, text.Length, cancellationToken);
            if (dictionaryEnd < 0 ||
                dictionaryEnd - dictionaryStart - 2 > limits.MaxObjectCharacters) {
                return false;
            }
            dictionaryBounds = (dictionaryStart, dictionaryEnd);
        }

        int streamIndex = SkipWhitespaceAndComments(text, dictionaryEnd, text.Length, cancellationToken);
        if (!IsKeywordAt(text, "stream", streamIndex, text.Length)) {
            return false;
        }

        if (!preparsedDictionaries.TryGetValue(objectIndex, out PdfDictionary? dictionary)) {
            try {
                dictionary = ParseDictionary(text,
                    dictionaryStart + 2,
                    dictionaryEnd - dictionaryStart - 2, limits,
                    cancellationToken: cancellationToken);
                preparsedDictionaries[objectIndex] = dictionary;
            } catch (Exception exception) when (exception is not OutOfMemoryException and not OperationCanceledException) {
                return false;
            }
        }

        if (!TryResolveDeclaredStreamLength(dictionary, declaredLengthValues, out int byteLength)) {
            return false;
        }

        int dataStart = SkipEOL(text, streamIndex + 6, text.Length);
        if (!TryGetDeclaredEndStreamIndex(
                text,
                dataStart,
                byteLength,
                text.Length,
                out int endStream)) {
            return false;
        }

        int endObject = SkipWhitespaceAndComments(text, endStream + 9, text.Length, cancellationToken);
        if (!IsKeywordAt(text, "endobj", endObject, text.Length)) {
            return false;
        }

        streamRange = (dataStart, endStream);
        return true;
    }

    private static Dictionary<(int ObjectNumber, int Generation), int> BuildScalarObjectIndex(
        PdfByteContentText text,
        IReadOnlyList<IndirectObjectHeader> objectMatches,
        List<(int Start, int End)> streamRanges,
        System.Diagnostics.Stopwatch parseTimer,
        PdfReadLimits limits,
        System.Threading.CancellationToken cancellationToken) {
        var values = new Dictionary<(int ObjectNumber, int Generation), int>();
        for (int i = 0; i < objectMatches.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if ((i & 127) == 0) {
                ThrowIfParsingTimeExceeded(parseTimer, limits);
            }

            IndirectObjectHeader match = objectMatches[i];
            if (IsInsideStreamRange(match.Index, streamRanges) ||
                match.ObjectNumber < 0 ||
                match.Generation < 0) {
                continue;
            }

            int bodyStart = match.Index + match.Length;
            int objectLimit = i + 1 < objectMatches.Count
                ? objectMatches[i + 1].Index
                : text.Length;
            // Most objects are dictionaries, arrays, strings or names, which are never a plain number.
            int valueStart = SkipWhitespaceAndComments(text, bodyStart, objectLimit, cancellationToken);
            if (valueStart < objectLimit && text[valueStart] is '<' or '[' or '(' or '/') continue;
            int endObject = IndexOfKeywordOutsideLiteralString(text, "endobj", bodyStart, objectLimit, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            int bodyLength = endObject - bodyStart;
            if (endObject < 0 || bodyLength < 0 || bodyLength > 256) {
                continue;
            }

            PooledTokenBuffer<PdfByteContentText> tokens;
            try {
                tokens = Tokenize(text, bodyStart, bodyLength, limits: null, trackEncodedStringSourceSpans: true, cancellationToken);
            } catch (Exception exception) when (exception is not OutOfMemoryException and not OperationCanceledException) {
                continue;
            }

            using (tokens) {
                if (tokens.Count == 1 &&
                    tokens[0].TryParseDouble(
                        tokens.Source,
                        out double value,
                        cancellationToken,
                        System.Globalization.NumberStyles.Float) &&
                    TryNormalizeStreamLength(value, out int byteLength)) {
                    values[(match.ObjectNumber, match.Generation)] = byteLength;
                }
            }
        }

        return values;
    }

    private static void AddOrderedStreamRange(
        List<(int Start, int End)> ranges,
        (int Start, int End) candidate) {
        if (ranges.Count == 0 || candidate.Start > ranges[ranges.Count - 1].End) {
            ranges.Add(candidate);
            return;
        }

        (int Start, int End) last = ranges[ranges.Count - 1];
        if (candidate.End > last.End) {
            ranges[ranges.Count - 1] = (last.Start, candidate.End);
        }
    }

    private static bool MergeStreamRanges(
        List<(int Start, int End)> ranges,
        List<(int Start, int End)> additions,
        System.Threading.CancellationToken cancellationToken) {
        if (additions.Count == 0) {
            return false;
        }

        var merged = new List<(int Start, int End)>(ranges.Count + additions.Count);
        int existingIndex = 0;
        int additionIndex = 0;
        while (existingIndex < ranges.Count || additionIndex < additions.Count) {
            cancellationToken.ThrowIfCancellationRequested();
            (int Start, int End) candidate;
            if (additionIndex >= additions.Count ||
                (existingIndex < ranges.Count &&
                 ranges[existingIndex].Start <= additions[additionIndex].Start)) {
                candidate = ranges[existingIndex++];
            } else {
                candidate = additions[additionIndex++];
            }

            AddOrderedStreamRange(merged, candidate);
        }

        bool changed = merged.Count != ranges.Count;
        if (!changed) {
            for (int i = 0; i < merged.Count; i++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (merged[i] != ranges[i]) {
                    changed = true;
                    break;
                }
            }
        }

        if (changed) {
            ranges.Clear();
            ranges.AddRange(merged);
        }

        return changed;
    }

    private static bool IsInsideStreamRange(int offset, List<(int Start, int End)> streamRanges) {
        int low = 0;
        int high = streamRanges.Count - 1;
        while (low <= high) {
            int middle = low + ((high - low) / 2);
            (int Start, int End) range = streamRanges[middle];
            if (offset < range.Start) {
                high = middle - 1;
            } else if (offset >= range.End) {
                low = middle + 1;
            } else {
                return true;
            }
        }

        return false;
    }

    private static bool TryNormalizeStreamLength(double value, out int byteLength) {
        byteLength = -1;
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            return false;
        }

        byteLength = (int)Math.Max(0D, Math.Min(int.MaxValue, value));
        return true;
    }

    private static bool TryGetDeclaredEndStreamIndex(
        PdfByteContentText text,
        int dataStart,
        int byteLength,
        int limit,
        out int endStream) {
        endStream = -1;
        if (byteLength < 0 || dataStart < 0 || dataStart > limit - byteLength) {
            return false;
        }

        int candidate = dataStart + byteLength;
        if (candidate < limit && text[candidate] == '\r') candidate++;
        if (candidate < limit && text[candidate] == '\n') candidate++;
        // A declared byte length establishes the start boundary even when binary data
        // directly precedes endstream (as in qpdf's compact stream serialization).
        if (candidate > limit - 9 || !MatchesAt(text, candidate, "endstream") ||
            !HasKeywordBoundary(text, candidate + 9, 0, limit)) {
            return false;
        }

        endStream = candidate;
        return true;
    }

    private static IndirectObjectHeader[] FindIndirectObjectHeaders(
        PdfByteContentText text,
        System.Diagnostics.Stopwatch parseTimer,
        PdfReadLimits limits,
        System.Threading.CancellationToken cancellationToken) {
        // Text length is already bounded by MaxInputBytes. Cap the estimate so stream
        // payloads containing header-shaped text cannot force a large eager allocation.
        using var headers = new PdfPooledValueBuilder<IndirectObjectHeader>(
            PdfCollectionSizing.BoundedInitialCapacity(text.Length / 64, 1_024));
        int maximumObjects = limits.GetMaxIndirectObjects(text.Length);
        int cursor = 0;
        while (TryFindIndirectObjectHeader(
            text,
            cursor,
            text.Length,
            out IndirectObjectHeader header,
            parseTimer,
            limits,
            cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            headers.Add(header);
            if (headers.Count > maximumObjects) {
                throw PdfReadLimit.Exceeded(
                    nameof(limits.MaxIndirectObjects),
                    maximumObjects,
                    headers.Count);
            }

            cursor = header.Index + header.Length;
        }

        cancellationToken.ThrowIfCancellationRequested();
        ThrowIfParsingTimeExceeded(parseTimer, limits);
        return headers.ToArray();
    }

    private static bool TryFindIndirectObjectHeader(
        PdfByteContentText text,
        int start,
        int limit,
        out IndirectObjectHeader header,
        System.Diagnostics.Stopwatch? parseTimer = null,
        PdfReadLimits? limits = null,
        System.Threading.CancellationToken cancellationToken = default) {
        header = default;
        if (start < 0) start = 0;
        if (limit > text.Length) limit = text.Length;
        if (start >= limit) return false;

        // An object header has exactly one "obj" suffix but may have many numeric
        // false starts in page content and streams. Search for that rarer suffix,
        // then let the same exact-offset parser validate the preceding numbers.
        int searchIndex = start;
        int lastTimeCheck = start;
        while (searchIndex <= limit - 3) {
            cancellationToken.ThrowIfCancellationRequested();
            if (searchIndex - lastTimeCheck >= 0x4000 && parseTimer is not null && limits is not null) {
                ThrowIfParsingTimeExceeded(parseTimer, limits);
                lastTimeCheck = searchIndex;
            }

            int searchLength = Math.Min(0x4000, limit - searchIndex);
            int keywordIndex = text.IndexOf("obj", searchIndex, searchLength);
            if (keywordIndex < 0) {
                if (searchIndex + searchLength == limit) break;
                searchIndex += searchLength - 2;
                continue;
            }

            searchIndex = keywordIndex + 3;
            int candidateIndex = keywordIndex;
            if (TrySkipHeaderWhitespaceBackward(text, start, ref candidateIndex, parseTimer, limits, cancellationToken) &&
                TrySkipHeaderDigitsBackward(text, start, ref candidateIndex, parseTimer, limits, cancellationToken) &&
                TrySkipHeaderWhitespaceBackward(text, start, ref candidateIndex, parseTimer, limits, cancellationToken) &&
                TrySkipHeaderDigitsBackward(text, start, ref candidateIndex, parseTimer, limits, cancellationToken) &&
                TryReadIndirectObjectHeaderAt(
                    text,
                    candidateIndex,
                    limit,
                    out header,
                    parseTimer,
                    limits,
                    cancellationToken)) {
                return true;
            }
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (parseTimer is not null && limits is not null) ThrowIfParsingTimeExceeded(parseTimer, limits);
        return false;
    }

    private static bool TrySkipHeaderWhitespaceBackward(
        PdfByteContentText text,
        int start,
        ref int index,
        System.Diagnostics.Stopwatch? parseTimer,
        PdfReadLimits? limits,
        System.Threading.CancellationToken cancellationToken) {
        int end = index;
        while (index > start && char.IsWhiteSpace(text[index - 1])) {
            index--;
            if ((index & 0x3FFF) == 0) {
                cancellationToken.ThrowIfCancellationRequested();
                if (parseTimer is not null && limits is not null) ThrowIfParsingTimeExceeded(parseTimer, limits);
            }
        }
        return index < end;
    }

    private static bool TrySkipHeaderDigitsBackward(
        PdfByteContentText text,
        int start,
        ref int index,
        System.Diagnostics.Stopwatch? parseTimer,
        PdfReadLimits? limits,
        System.Threading.CancellationToken cancellationToken) {
        int end = index;
        while (index > start && char.IsDigit(text[index - 1])) {
            index--;
            if ((index & 0x3FFF) == 0) {
                cancellationToken.ThrowIfCancellationRequested();
                if (parseTimer is not null && limits is not null) ThrowIfParsingTimeExceeded(parseTimer, limits);
            }
        }
        return index < end;
    }

    private static bool TryReadIndirectObjectHeaderAt(
        PdfByteContentText text,
        int index,
        int limit,
        out IndirectObjectHeader header,
        System.Diagnostics.Stopwatch? parseTimer = null,
        PdfReadLimits? limits = null,
        System.Threading.CancellationToken cancellationToken = default) {
        header = default;
        if (index < 0 ||
            index >= limit ||
            limit > text.Length ||
            !char.IsDigit(text[index]) ||
            (index > 0 && char.IsDigit(text[index - 1]))) {
            return false;
        }

        if (!TryReadNonNegativeInteger(
                text,
                index,
                limit,
                out int objectNumber,
                out int cursor,
                parseTimer,
                limits,
                cancellationToken) ||
            cursor >= limit ||
            !char.IsWhiteSpace(text[cursor])) {
            return false;
        }

        SkipIndirectObjectHeaderWhitespace(
            text,
            ref cursor,
            limit,
            parseTimer,
            limits,
            cancellationToken);

        if (!TryReadNonNegativeInteger(
                text,
                cursor,
                limit,
                out int generation,
                out cursor,
                parseTimer,
                limits,
                cancellationToken) ||
            cursor >= limit ||
            !char.IsWhiteSpace(text[cursor])) {
            return false;
        }

        SkipIndirectObjectHeaderWhitespace(
            text,
            ref cursor,
            limit,
            parseTimer,
            limits,
            cancellationToken);

        if (cursor > limit - 3 ||
            text[cursor] != 'o' ||
            text[cursor + 1] != 'b' ||
            text[cursor + 2] != 'j') {
            return false;
        }

        int end = cursor + 3;
        header = new IndirectObjectHeader(
            index,
            end - index,
            objectNumber,
            generation);
        return true;
    }

    private static bool TryReadNonNegativeInteger(
        string text,
        int index,
        int limit,
        out int value,
        out int end,
        System.Diagnostics.Stopwatch? parseTimer = null,
        PdfReadLimits? limits = null,
        System.Threading.CancellationToken cancellationToken = default) =>
        TryReadNonNegativeInteger(new PdfStringContentText(text), index, limit, out value, out end, parseTimer, limits, cancellationToken);

    private static bool TryReadNonNegativeInteger<TText>(
        TText text,
        int index,
        int limit,
        out int value,
        out int end,
        System.Diagnostics.Stopwatch? parseTimer,
        PdfReadLimits? limits,
        System.Threading.CancellationToken cancellationToken) where TText : struct, IPdfContentText {
        value = 0;
        end = index;
        if (index < 0 || index >= limit || !char.IsDigit(text[index])) {
            return false;
        }

        int parsed = 0;
        bool overflow = false;
        while (end < limit && char.IsDigit(text[end])) {
            if ((end & 0x3FFF) == 0) {
                cancellationToken.ThrowIfCancellationRequested();
                if (parseTimer is not null && limits is not null) ThrowIfParsingTimeExceeded(parseTimer, limits);
            }

            if (!overflow) {
                int digit = text[end] - '0';
                if (parsed > (int.MaxValue - digit) / 10) {
                    overflow = true;
                } else {
                    parsed = parsed * 10 + digit;
                }
            }
            end++;
        }

        if (overflow) {
            return false;
        }

        value = parsed;
        return true;
    }

    private static void SkipIndirectObjectHeaderWhitespace(
        PdfByteContentText text,
        ref int index,
        int limit,
        System.Diagnostics.Stopwatch? parseTimer,
        PdfReadLimits? limits,
        System.Threading.CancellationToken cancellationToken) {
        while (index < limit && char.IsWhiteSpace(text[index])) {
            if ((index & 0x3FFF) == 0) {
                cancellationToken.ThrowIfCancellationRequested();
                if (parseTimer is not null && limits is not null) ThrowIfParsingTimeExceeded(parseTimer, limits);
            }

            index++;
        }
    }

    private readonly struct IndirectObjectHeader {
        internal IndirectObjectHeader(
            int index,
            int length,
            int objectNumber,
            int generation) {
            Index = index;
            Length = length;
            ObjectNumber = objectNumber;
            Generation = generation;
        }

        internal int Index { get; }
        internal int Length { get; }
        internal int ObjectNumber { get; }
        internal int Generation { get; }
    }

    private static bool ContainsIndirectObjectHeader(PdfByteContentText text, int start, int limit,
        System.Threading.CancellationToken cancellationToken = default) {
        return TryFindIndirectObjectHeader(text, start, limit, out _, cancellationToken: cancellationToken);
    }

    private static bool IsIndirectObjectHeaderAt(PdfByteContentText text, int index,
        System.Threading.CancellationToken cancellationToken = default) {
        return TryReadIndirectObjectHeaderAt(text, index, text.Length, out _, cancellationToken: cancellationToken);
    }

    // Some writers leave no white space between the number an object holds and its endobj.
    private static bool IsNumberBeforeObjectEnd<TText>(TText text, int index, int start, string keyword) where TText : struct, IPdfContentText =>
        index > start && text[index - 1] is >= '0' and <= '9' && string.Equals(keyword, "endobj", StringComparison.Ordinal) &&
        IsWholeNumber(text, index, start);

    private static bool IsWholeNumber<TText>(TText text, int end, int start) where TText : struct, IPdfContentText {
        int first = end;
        while (first > start && text[first - 1] is >= '0' and <= '9' or '.' or '-' or '+') first--;
        return first == start || HasKeywordBoundary(text, first - 1, start, end);
    }

    private static int IndexOfKeywordOutsideLiteralString(PdfByteContentText text, string keyword, int start, int limit,
        System.Threading.CancellationToken cancellationToken = default) {
        if (start < 0) start = 0;
        if (limit > text.Length) limit = text.Length;

        int literalDepth = 0;
        bool escaped = false, inComment = false;
        for (int i = start; i < limit; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            char c = text[i];
            if (literalDepth > 0) {
                if (escaped) {
                    escaped = false;
                    continue;
                }

                if (c == '\\') {
                    escaped = true;
                    continue;
                }

                if (c == '(') {
                    literalDepth++;
                    continue;
                }

                if (c == ')') {
                    literalDepth--;
                }

                continue;
            }

            if (c == '%') inComment = true;
            else if (c is '\r' or '\n') inComment = false;
            if (c == '(') {
                literalDepth = 1;
                continue;
            }

            if (i + keyword.Length <= limit &&
                MatchesAt(text, i, keyword) &&
                (HasKeywordBoundary(text, i - 1, start, limit) || !inComment && IsNumberBeforeObjectEnd(text, i, start, keyword)) &&
                HasKeywordBoundary(text, i + keyword.Length, start, limit)) {
                return i;
            }
        }

        return -1;
    }

    private static int FindDictEnd(string text, int dictStart, int limit,
        System.Threading.CancellationToken cancellationToken = default) =>
        FindDictEnd(new PdfStringContentText(text), dictStart, limit, cancellationToken);

    private static int FindDictEnd(PdfByteContentText text, int dictStart, int limit,
        System.Threading.CancellationToken cancellationToken) =>
        text.TryGetWholeArray(out byte[]? array)
            ? FindDictEnd(new PdfByteArrayContentText(array!), dictStart, limit, cancellationToken, text.Source)
            : FindDictEnd<PdfByteContentText>(text, dictStart, limit, cancellationToken);

    // lineEndsKey is the identity that line ends are remembered under when it isn't the text itself: a borrowed array
    // can be edited in place between two reads, so its line ends belong to the view of one read.
    private static int FindDictEnd<TText>(TText text, int dictStart, int limit,
        System.Threading.CancellationToken cancellationToken, object? lineEndsKey = null) where TText : struct, IPdfContentText {
        int depth = 0;
        // Once a literal string or comment runs to the limit, later ones would too; they are scanned as plain bytes.
        bool literalsEnd = true, commentsEnd = true;
        for (int i = dictStart; i + 1 < limit; i++) {
#if NET8_0_OR_GREATER
            if (typeof(TText) == typeof(PdfByteArrayContentText)) {
                // No other character changes what the scan does, so names, numbers and references are passed over at once.
                cancellationToken.ThrowIfCancellationRequested();
                int next = ((byte[])text.Source).AsSpan(i, limit - 1 - i).IndexOfAny("<>(%"u8);
                if (next < 0) return -1;
                i += next;
            }
#endif
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            char c = text[i]; char n = text[i + 1];
            if (c == '<' && n == '<') { depth++; i++; continue; }
            if (c == '>' && n == '>') { depth--; i++; if (depth == 0) return i + 1; continue; }
            if (depth == 0) continue;
            // Strings and comments are data: a hex string closing before the dictionary does (<FEFF0041>>>) or a
            // literal string holding >> must not end it. An unterminated one is scanned as before.
            int skipped = -1;
            if (c == '<') skipped = FindHexStringEnd(text, i, limit, cancellationToken);
            else if (c == '(' && literalsEnd) literalsEnd = (skipped = FindLiteralStringEnd(text, i, limit, cancellationToken)) > i;
            else if (c == '%' && commentsEnd) commentsEnd = (skipped = FindCommentEnd(text, lineEndsKey ?? text.Source, i, limit, cancellationToken)) > i;
            if (skipped > i) i = skipped - 1;
        }
        return -1;
    }

    // Kept apart from FindDictEnd so that only a dictionary holding a comment allocates the index lookup's closure.
    private static int FindCommentEnd<TText>(TText text, object lineEndsKey, int start, int limit, System.Threading.CancellationToken cancellationToken)
        where TText : struct, IPdfContentText {
        CommentLineEndIndex lineEnds = CommentLineEnds.GetValue(lineEndsKey,
            _ => CommentLineEndIndex.Create(text, cancellationToken));
        return lineEnds.FindEnd(text, start, limit, cancellationToken);
    }

    private static int FindHexStringEnd<TText>(TText text, int start, int limit, System.Threading.CancellationToken cancellationToken) where TText : struct, IPdfContentText {
        for (int i = start + 1; i < limit; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            char c = text[i];
            if (c == '>') return i + 1;
            if (!Uri.IsHexDigit(c) && c is not (' ' or '\t' or '\r' or '\n' or '\f' or '\0')) return -1;
        }
        return -1;
    }

    private static int FindLiteralStringEnd<TText>(TText text, int start, int limit, System.Threading.CancellationToken cancellationToken) where TText : struct, IPdfContentText {
        int depth = 0;
        for (int i = start; i < limit; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            char c = text[i];
            if (c == '\\') { i++; continue; }
            if (c == '(') depth++;
            else if (c == ')' && --depth == 0) return i + 1;
        }
        return -1;
    }

    // A sparse next-line index is shared by dictionary scans of the same source text.
    // Raw header discovery can produce many candidates inside one long PDF comment.
    private sealed class CommentLineEndIndex {
        private const int BlockShift = 10;
        private const int BlockLength = 1 << BlockShift;
        private readonly int[] _nextLineEnd;

        private CommentLineEndIndex(int[] nextLineEnd) => _nextLineEnd = nextLineEnd;

        internal static CommentLineEndIndex Create<TText>(TText text, System.Threading.CancellationToken cancellationToken) where TText : struct, IPdfContentText {
            var nextLineEnd = new int[(text.Length >> BlockShift) + 2];
            for (int i = 0; i < nextLineEnd.Length; i++) nextLineEnd[i] = -1;
            int next = -1;
            for (int i = text.Length - 1; i >= 0; i--) {
                if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (text[i] is '\r' or '\n') next = i;
                if ((i & (BlockLength - 1)) == 0) nextLineEnd[i >> BlockShift] = next;
            }
            return new CommentLineEndIndex(nextLineEnd);
        }

        internal int FindEnd<TText>(TText text, int start, int limit, System.Threading.CancellationToken cancellationToken) where TText : struct, IPdfContentText {
            int from = start + 1;
            int blockEnd = Math.Min(limit, ((from >> BlockShift) + 1) << BlockShift);
            for (int i = from; i < blockEnd; i++) {
                if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (text[i] is '\r' or '\n') return i;
            }
            if (blockEnd >= limit) return -1;
            int next = _nextLineEnd[blockEnd >> BlockShift];
            return next >= 0 && next < limit ? next : -1;
        }
    }

    private static int IndexOfKeywordCancellable<TText>(TText text, string keyword, int start, int limit,
        System.Threading.CancellationToken cancellationToken) where TText : struct, IPdfContentText {
        if (start < 0) start = 0;
        if (limit > text.Length) limit = text.Length;
        const int window = 65536;
        for (int index = start; index < limit; index += window) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(limit - index, window + keyword.Length - 1);
            int found = text.IndexOf(keyword, index, count);
            while (found >= 0) {
                cancellationToken.ThrowIfCancellationRequested();
                if (HasKeywordBoundary(text, found - 1, start, limit) &&
                    HasKeywordBoundary(text, found + keyword.Length, start, limit)) return found;
                int next = found + 1;
                int end = index + count;
                found = next < end ? text.IndexOf(keyword, next, end - next) : -1;
            }
        }
        return -1;
    }

    // Ordinal comparison at an index the caller has already bounded, as string.CompareOrdinal(text, index, value, 0, value.Length) == 0.
    private static bool MatchesAt<TText>(TText text, int index, string value) where TText : struct, IPdfContentText {
        for (int offset = 0; offset < value.Length; offset++) {
            if (text[index + offset] != value[offset]) return false;
        }
        return true;
    }

    private static bool HasKeywordBoundary<TText>(TText text, int idx, int start, int limit) where TText : struct, IPdfContentText {
        if (idx < start || idx >= limit) {
            return true;
        }

        char c = text[idx];
        return char.IsWhiteSpace(c) || c is '<' or '>' or '[' or ']' or '%';
    }

    private static int SkipEOL<TText>(TText text, int idx, int limit) where TText : struct, IPdfContentText {
        if (idx < limit) {
            if (text[idx] == '\r') idx++;
            if (idx < limit && text[idx] == '\n') idx++;
        }
        return idx;
    }

    private static string SafeSliceCancellable(string s, int start, int length, int maxLen,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        int len = Math.Min(length, Math.Max(0, maxLen));
        if (start < 0) start = 0;
        if (start + len > s.Length) len = s.Length - start;
        if (len <= 0) return string.Empty;
        return PdfEncoding.StringSliceCancellable(s, start, len, cancellationToken);
    }

    private static string SafeSliceCancellable(PdfByteContentText text, int start, int length, int maxLength,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        int count = SafeSliceLength(text.Length, ref start, length, maxLength);
        return count == 0 ? string.Empty : text.Substring(start, count, cancellationToken);
    }

    // The window SafeSliceCancellable copies, for parsers that read it in place.
    private static int SafeSliceLength(int sourceLength, ref int start, int length, int maxLength) {
        int count = Math.Min(length, Math.Max(0, maxLength));
        if (start < 0) start = 0;
        if (start + count > sourceLength) count = sourceLength - start;
        if (count > 0) return count;
        start = Math.Min(start, sourceLength);
        return 0;
    }

    // The bounded window without surrounding whitespace, read in place rather than copied.
    private static int SafeTrimmedSliceLength(PdfByteContentText text, ref int start, int length, int maxLength,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        int count = SafeSliceLength(text.Length, ref start, length, maxLength);
        int end = start + count;
        while (start < end && char.IsWhiteSpace(text[start])) {
            if ((start & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            start++;
        }
        while (end > start && char.IsWhiteSpace(text[end - 1])) {
            if ((end & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            end--;
        }
        return end - start;
    }
}
