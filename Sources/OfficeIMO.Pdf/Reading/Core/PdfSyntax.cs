using System.Text.RegularExpressions;

namespace OfficeIMO.Pdf;

internal static partial class PdfSyntax {
    private static readonly TimeSpan RegexTimeout = TimeSpan.FromSeconds(2);
#if NET8_0_OR_GREATER
    private static readonly Regex StreamRegex = new Regex(@"<<(.*?)>>\s*stream\r?\n([\s\S]*?)\r?\nendstream", RegexOptions.Compiled | RegexOptions.Singleline | RegexOptions.NonBacktracking, RegexTimeout);
#else
    private static readonly Regex StreamRegex = new Regex(@"<<(.*?)>>\s*stream\r?\n([\s\S]*?)\r?\nendstream", RegexOptions.Compiled | RegexOptions.Singleline, RegexTimeout);
#endif
    internal static (Dictionary<int, PdfIndirectObject> Map, string TrailerRaw) ParseObjects(byte[] pdf) {
        return ParseObjects(pdf, null, out _, out _);
    }

    internal static (Dictionary<int, PdfIndirectObject> Map, string TrailerRaw) ParseObjects(byte[] pdf, PdfLoadOptions? options) {
        return ParseObjects(pdf, options, out _, out _);
    }

    // Used only to validate the other objects of a persisted signature before
    // admitting an oversized generated /Contents reservation.
    internal static Dictionary<int, PdfIndirectObject> ParseObjectsWithSignatureReservation(
        byte[] pdf,
        PdfLoadOptions options,
        Func<byte[], int, int, bool> isOversizedSignatureReservation) =>
        ParseObjectsCore(new PdfByteContentText((ReadOnlyMemory<byte>)pdf), options, out _, out _, retainOwnedStreamSlices: false,
            CancellationToken.None, (start, end) => isOversizedSignatureReservation(pdf, start, end)).Map;

    internal static (Dictionary<int, PdfIndirectObject> Map, string TrailerRaw) ParseObjects(
        byte[] pdf,
        PdfLoadOptions? options,
        out PdfRepairReport repairReport) {
        return ParseObjects(pdf, options, out repairReport, out _);
    }

    internal static (Dictionary<int, PdfIndirectObject> Map, string TrailerRaw) ParseObjects(
        ReadOnlyMemory<byte> pdf,
        PdfLoadOptions? options,
        out PdfRepairReport repairReport,
        out long decodedStreamBytes,
        CancellationToken cancellationToken = default) =>
        ParseObjectsCore(
            new PdfByteContentText(pdf),
            options,
            out repairReport,
            out decodedStreamBytes,
            retainOwnedStreamSlices: false,
            cancellationToken);

    internal static (Dictionary<int, PdfIndirectObject> Map, string TrailerRaw) ParseOwnedObjects(
        ReadOnlyMemory<byte> ownedPdf,
        PdfLoadOptions? options,
        out PdfRepairReport repairReport,
        out long decodedStreamBytes,
        CancellationToken cancellationToken) =>
        ParseObjectsCore(
            new PdfByteContentText(ownedPdf),
            options,
            out repairReport,
            out decodedStreamBytes,
            retainOwnedStreamSlices: true,
            cancellationToken);

    // Most of the few objects in a small file are read anyway, so checking them first would only read them twice.
    private const int MaximumEagerObjects = 32;

    internal static (Dictionary<int, PdfIndirectObject> Map, string TrailerRaw) ParseObjectsCore(
        PdfByteContentText text,
        PdfLoadOptions? options,
        out PdfRepairReport repairReport,
        out long decodedStreamBytes,
        bool retainOwnedStreamSlices,
        CancellationToken cancellationToken,
        Func<int, int, bool>? isOversizedSignatureReservation = null) {
        cancellationToken.ThrowIfCancellationRequested();
        decodedStreamBytes = 0;
        PdfReadLimits limits = options?.Limits ?? new PdfReadLimits();
        limits.Validate();
        PdfParsingMode parsingMode = options?.ParsingMode ?? PdfParsingMode.Lenient;
        if (parsingMode != PdfParsingMode.Lenient && parsingMode != PdfParsingMode.Strict) {
            throw new ArgumentOutOfRangeException(nameof(options), parsingMode, "Unsupported PDF parsing mode.");
        }

        var repairDiagnostics = new List<PdfRepairDiagnostic>();
        if (text.Length > limits.MaxInputBytes) {
            throw PdfReadLimit.InputTooLarge(limits.MaxInputBytes, text.Length);
        }

        var parseTimer = System.Diagnostics.Stopwatch.StartNew();
        // Latin-1 maps each byte to the character with the same value, so the file is scanned as text in place.
        using ClassicXrefSectionMemo xrefSections = ClassicXrefSectionMemo.Enter(text);
        IndirectObjectHeader[] matches = FindIndirectObjectHeaders(text, parseTimer, limits, cancellationToken);
        // The structural header scan has already enforced MaxIndirectObjects and holds one
        // entry per header, so sizing the per-object maps from it stays within that bound.
        // Growing them instead allocated every intermediate table of a large document.
        int initialObjectCapacity = matches.Length;
        var map = new Dictionary<int, PdfIndirectObject>(initialObjectCapacity);
        var parsedOffsets = new Dictionary<int, int>(initialObjectCapacity);
        var definitionCounts = new Dictionary<(int Id, int Generation), int>(initialObjectCapacity);
        var streamLocations = new List<(int Id, int Generation, int DataStart)>();
        var streamDataRanges = new List<(int Start, int End)>();

        cancellationToken.ThrowIfCancellationRequested();
        ThrowIfParsingTimeExceeded(parseTimer, limits);
        Dictionary<(int ObjectNumber, int Generation), int> declaredLengthValues =
            BuildDeclaredLengthValueIndex(
                text,
                matches,
                parseTimer,
                limits,
                out Dictionary<int, PdfDictionary> preparsedDictionaries,
                out (int Start, int End)[] dictionaryBounds,
                cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();

        // Plain dictionaries of an owned input are validated here and built on first use, like the
        // objects of object streams. Borrowed input could change after loading, so it is parsed eagerly.
        PdfDeferredObjectSource? classicDeferredSource = retainOwnedStreamSlices && !text.IsSeekable && matches.Length > MaximumEagerObjects
            ? PdfDeferredObjectSource.ForClassicDictionaries(text, limits)
            : null;
        DeferredObjectScan? classicDeferredScan = classicDeferredSource is null ? null : new DeferredObjectScan();
        for (int i = 0; i < matches.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if ((i & 127) == 0) {
                ThrowIfParsingTimeExceeded(parseTimer, limits);
            }

            int id = matches[i].ObjectNumber;
            int gen = matches[i].Generation;
            if (IsInsideKnownStream(matches[i].Index, streamDataRanges)) continue;
            var definitionKey = (Id: id, Generation: gen);
            definitionCounts.TryGetValue(definitionKey, out int definitionCount);
            definitionCounts[definitionKey] = definitionCount + 1;
            int start = matches[i].Index;
            int bodyStart = matches[i].Index + matches[i].Length;
            int end = FindObjectEnd(
                text,
                start,
                declaredLengthValues,
                limits,
                preparsedDictionaries: preparsedDictionaries,
                objectBodyStart: bodyStart,
                cancellationToken: cancellationToken);
            if (end < 0) {
                HandleStructuralDefect(
                    parsingMode,
                    repairDiagnostics,
                    "missing-end-object",
                    "Indirect object " + id.ToString(System.Globalization.CultureInfo.InvariantCulture) + " has no readable endobj boundary; lenient parsing used the next object or end of file.",
                    id);
                end = (i + 1 < matches.Length) ? matches[i + 1].Index : text.Length;
            }

            if (isOversizedSignatureReservation is not null &&
                end - start > limits.MaxObjectCharacters &&
                isOversizedSignatureReservation(start, end)) continue;

            int preliminaryBodyEnd = end;
            if (preliminaryBodyEnd - 6 >= bodyStart && MatchesAt(text, preliminaryBodyEnd - 6, "endobj")) {
                preliminaryBodyEnd -= 6;
            }

            int preliminaryBodyCharacters = preliminaryBodyEnd - bodyStart;
            int firstBodyCharacter = SkipWhitespaceAndComments(text, bodyStart, preliminaryBodyEnd, cancellationToken);

            void ReportUnreadableObject() => HandleStructuralDefect(parsingMode, repairDiagnostics,
                "unreadable-indirect-object", "Indirect object " + id.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " could not be read completely; feature detection retains conservative source markers.", id);

            if (firstBodyCharacter + 1 >= preliminaryBodyEnd || text[firstBodyCharacter] != '<' || text[firstBodyCharacter + 1] != '<') {
                if (preliminaryBodyCharacters > limits.MaxObjectCharacters) {
                    throw PdfReadLimit.Exceeded(nameof(limits.MaxObjectCharacters), limits.MaxObjectCharacters, preliminaryBodyCharacters);
                }

                int arrayStart = bodyStart;
                int arrayLength = SafeTrimmedSliceLength(text, ref arrayStart, preliminaryBodyCharacters, limits.MaxObjectCharacters, cancellationToken);
                var parsedArray = ParseTopLevelObject(text, arrayStart, arrayLength, limits, true, cancellationToken);
                if (parsedArray is not null) {
                    if (parsedArray.HasIncompleteSyntax) ReportUnreadableObject();
                    map[id] = new PdfIndirectObject(id, gen, parsedArray);
                    parsedOffsets[id] = start;
                    continue;
                }
                ReportUnreadableObject();
                continue;
            }

            // Extract dictionary (balanced << >>) within object bounds
            int dictStart = firstBodyCharacter;
            if (dictStart >= 0) {
                (int scannedStart, int scannedEnd) = dictionaryBounds[i];
                // Reuse the discovery scan when its whole dictionary fits in the resolved object.
                // An incomplete or repaired object still needs the boundary-bounded scan.
                int dictEnd = scannedStart == dictStart && scannedEnd > dictStart && scannedEnd <= end
                    ? scannedEnd
                    : FindDictEnd(text, dictStart, end, cancellationToken);
                if (dictEnd > dictStart) {
                    int dictionaryCharacters = dictEnd - (dictStart + 2);
                    if (dictionaryCharacters > limits.MaxObjectCharacters) {
                        throw PdfReadLimit.Exceeded(nameof(limits.MaxObjectCharacters), limits.MaxObjectCharacters, dictionaryCharacters);
                    }

                    if (classicDeferredSource is not null &&
                        !preparsedDictionaries.ContainsKey(start) &&
                        TryScanDeferrableClassicDictionary(text, dictStart, dictEnd, end, preliminaryBodyEnd, limits,
                            classicDeferredScan!, out PdfDeferredObjectSummary deferredSummary, cancellationToken)) {
                        map[id] = new PdfIndirectObject(id, gen, classicDeferredSource, deferredSummary);
                        parsedOffsets[id] = start;
                        continue;
                    }

                    PdfDictionary? dict;
                    if (!preparsedDictionaries.TryGetValue(start, out dict)) {
                        try { dict = ParseDictionary(text, dictStart + 2, dictionaryCharacters, limits, cancellationToken: cancellationToken); }
                        catch (Exception ex) when (ex is not OutOfMemoryException and not OfficeLimitExceededException { Owner: OfficeLimitOwners.Pdf } and not OperationCanceledException) { dict = null; }
                    }
                    if (dict is null) {
                        ReportUnreadableObject();
                        continue;
                    }
                    if (dict.HasIncompleteSyntax) ReportUnreadableObject();

                    // Check for stream section; prefer dictionary /Length when available
                    int streamKw = IndexOfKeywordCancellable(text, "stream", dictEnd, end, cancellationToken);
                    int tailStart = SkipWhitespaceAndComments(text, dictEnd, preliminaryBodyEnd, cancellationToken);
                    if (tailStart < preliminaryBodyEnd && tailStart != streamKw) ReportUnreadableObject();
                    if (streamKw >= 0) {
                        int dataStart = SkipEOL(text, streamKw + 6, end);
                        streamLocations.Add((id, gen, dataStart));
                        // Prefer the declared direct or indirect /Length so object-like
                        // bytes inside a valid stream remain data rather than structure.
                        int byteStart = dataStart;
                        int byteLen = -1;
                        bool hasResolvedLength = TryGetResolvedLength(dict, map, out byteLen) ||
                            TryResolveDeclaredStreamLength(dict, declaredLengthValues, out byteLen);
                        int endStream = hasResolvedLength &&
                            TryGetDeclaredEndStreamIndex(text, dataStart, byteLen, end, out int declaredEndStream)
                                ? declaredEndStream
                                : FindEndStreamBeforeEndObject(text, dataStart, end, cancellationToken);
                        if (endStream > dataStart) streamDataRanges.Add((dataStart, endStream));
                        if (hasResolvedLength &&
                            endStream >= dataStart &&
                            !DeclaredStreamLengthEndsAt(text, dataStart, byteLen, endStream)) {
                            int recoveredLength = GetRecoveredStreamLength(text, dataStart, endStream);
                            HandleStructuralDefect(
                                parsingMode,
                                repairDiagnostics,
                                "incorrect-stream-length",
                                "Stream object " + id.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                                " declares /Length " + byteLen.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                                " but its readable endstream boundary indicates " + recoveredLength.ToString(System.Globalization.CultureInfo.InvariantCulture) + " bytes.",
                                id);
                            byteLen = recoveredLength;
                        } else if (!hasResolvedLength &&
                            !dict.Items.ContainsKey("Length") &&
                            endStream >= dataStart) {
                            byteLen = GetRecoveredStreamLength(text, dataStart, endStream);
                            HandleStructuralDefect(
                                parsingMode,
                                repairDiagnostics,
                                "missing-stream-length",
                                "Stream object " + id.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                                " has no /Length; lenient parsing used its endstream boundary.",
                                id);
                        } else if (byteLen < 0 && (endStream > dataStart || endStream == dataStart && dict.Get<PdfReference>("Length") is not null)) {
                            byteLen = GetRecoveredStreamLength(text, dataStart, endStream);
                        }
                        if (byteLen >= 0) {
                            if (byteLen > limits.MaxRawStreamBytes) {
                                throw PdfReadLimit.Exceeded(nameof(limits.MaxRawStreamBytes), limits.MaxRawStreamBytes, byteLen);
                            }

                            if (byteStart >= 0 && byteLen >= 0 && byteStart + byteLen <= text.Length) {
                                PdfStream stream = text.CreateStream(dict, byteStart, byteLen, retainOwnedStreamSlices, cancellationToken);
                                map[id] = new PdfIndirectObject(id, gen, stream);
                                parsedOffsets[id] = start;
                                continue;
                            }
                        }
                    }
                    // No stream; store dictionary-only object
                    if (streamKw >= 0) ReportUnreadableObject();
                    map[id] = new PdfIndirectObject(id, gen, dict);
                    parsedOffsets[id] = start;
                }
            }

            if (!parsedOffsets.TryGetValue(id, out int parsedOffset) || parsedOffset != start) {
                if (preliminaryBodyCharacters > limits.MaxObjectCharacters) {
                    throw PdfReadLimit.Exceeded(nameof(limits.MaxObjectCharacters), limits.MaxObjectCharacters, preliminaryBodyCharacters);
                }

                int valueStart = bodyStart;
                int valueLength = SafeTrimmedSliceLength(text, ref valueStart, preliminaryBodyCharacters, limits.MaxObjectCharacters, cancellationToken);
                var parsed = ParseTopLevelObject(text, valueStart, valueLength, limits, true, cancellationToken);
                if (parsed is not null) {
                    map[id] = new PdfIndirectObject(id, gen, parsed);
                    parsedOffsets[id] = start;
                } else ReportUnreadableObject();
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        ValidateActiveCrossReference(text, map, parsedOffsets, parsingMode, repairDiagnostics, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        ResolveIndirectStreamLengths(map, text, streamLocations, limits, retainOwnedStreamSlices, cancellationToken);
        HashSet<int> activeClassicObjectNumbers = PdfCollectionSizing.CreateHashSet<int>(map.Count, map.Count);
        var xrefScanBudget = new XrefObjectScanBudget(limits, parseTimer);
        var decodedStreamBudget = new PdfDecodedStreamBudget(limits);
        bool reportedIncompleteXref = false;
        void ReportIncompleteXref() {
            if (reportedIncompleteXref) return;
            reportedIncompleteXref = true;
            HandleStructuralDefect(parsingMode, repairDiagnostics, "unreadable-indirect-object",
                "Cross-reference stream entries could not be read completely.", null);
        }
        bool appliedXrefStreamEntries = ApplyClassicXrefEntries(map, text, parsedOffsets, activeClassicObjectNumbers, limits, xrefScanBudget, decodedStreamBudget, ReportIncompleteXref, out bool appliedClassicEntries, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        appliedXrefStreamEntries = ApplyXrefStreamEntries(map, text, parsedOffsets, limits, xrefScanBudget, decodedStreamBudget, ReportIncompleteXref, cancellationToken) || appliedXrefStreamEntries;
        cancellationToken.ThrowIfCancellationRequested();
        string trailerRaw = GetActiveTrailerRaw(text, map, parsedOffsets, limits, cancellationToken);
        if (IndexOfSecurityMarker(trailerRaw, "/Prev", 0, cancellationToken) < 0) {
            foreach (KeyValuePair<(int Id, int Generation), int> definition in definitionCounts) {
                cancellationToken.ThrowIfCancellationRequested();
                if (definition.Value <= 1) continue;
                string identifier = definition.Key.Id.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":" + definition.Key.Generation.ToString(System.Globalization.CultureInfo.InvariantCulture);
                HandleStructuralDefect(parsingMode, repairDiagnostics, "duplicate-object-identifier", "Indirect object " + identifier + " is defined " + definition.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) + " times without an incremental /Prev chain; lenient parsing retained the last readable definition.", definition.Key.Id);
            }
        }
        PdfStandardSecurityHandler? decryptor = null;
        int? encryptObjectNumber = FindEncryptReference(map, trailerRaw, limits, cancellationToken)?.ObjectNumber;
        // A direct /Encrypt dictionary in the trailer is not an object, so no object is left undecrypted for it.
        if (encryptObjectNumber.HasValue || ReadDirectTrailerEncryptionDictionary(trailerRaw, limits, cancellationToken) is not null) {
            TryCreateDecryptor(map, trailerRaw, options, out decryptor, cancellationToken);
            if (decryptor is not null) {
                DecryptObjects(map, decryptor, encryptObjectNumber, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
            }
        }

        // Objects of a lost section are recovered by scanning. The readable sections stay authoritative
        // for the objects they describe, so an update is never undone by an earlier version.
        HashSet<int>? readableChainObjects = GetObjectsOfBrokenXrefChain(map, text, parsedOffsets, xrefScanBudget, limits, decodedStreamBudget, cancellationToken);
        if (readableChainObjects is not null) {
            HandleStructuralDefect(parsingMode, repairDiagnostics, "broken-xref-chain",
                "An earlier cross-reference section named by /Prev could not be read; lenient parsing recovered its objects with a bounded scan.", null);
            ExpandObjectStreams(map, parsedOffsets, null, text.Length, limits, decodedStreamBudget, ReportUnreadableCompressedObject, cancellationToken, readableChainObjects);
        }
        if (appliedXrefStreamEntries) {
            // Xref streams are never encrypted, but the object streams they reference can be.
            // Materialize compressed objects only after authentication and decryption so their
            // decoded bytes are charged exactly once and no encrypted payload is parsed as data.
            ApplyCompressedXrefStreamEntries(map, text, parsedOffsets, limits, xrefScanBudget, decodedStreamBudget, ReportUnreadableCompressedObject, ReportRelocatedCompressedObject, parsingMode == PdfParsingMode.Strict, cancellationToken);
        } else if (readableChainObjects is null) {
            // Compatibility fallback for simple parser-supported files whose compressed objects are only discoverable by scanning.
            ExpandObjectStreams(map, parsedOffsets, appliedClassicEntries ? activeClassicObjectNumbers : null, text.Length, limits, decodedStreamBudget, ReportUnreadableCompressedObject, cancellationToken);
        }
        void ReportUnreadableCompressedObject(int objectNumber) => HandleStructuralDefect(parsingMode, repairDiagnostics,
            "unreadable-indirect-object", "Compressed object content could not be read completely.", objectNumber);
        void ReportRelocatedCompressedObject(int objectNumber) => HandleStructuralDefect(parsingMode, repairDiagnostics,
            "compressed-object-index-mismatch", parsingMode == PdfParsingMode.Strict
                ? "The cross-reference index of a compressed object does not match its object stream header."
                : "The cross-reference index of a compressed object does not match its object stream header; lenient parsing located the object by its number.", objectNumber);
        var unreadableObjects = new HashSet<int?>();
        foreach (PdfRepairDiagnostic diagnostic in repairDiagnostics) {
            cancellationToken.ThrowIfCancellationRequested();
            if (diagnostic.Code == "unreadable-indirect-object") unreadableObjects.Add(diagnostic.ObjectNumber);
        }
        foreach (var entry in map.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!entry.IsValueBuilt) continue; // Deferred objects passed the complete-syntax scan.
            bool incomplete = entry.Value.HasIncompleteSyntax ||
                (entry.Value is PdfStream stream && stream.Dictionary.HasIncompleteSyntax);
            if (incomplete && unreadableObjects.Add(entry.ObjectNumber))
                HandleStructuralDefect(parsingMode, repairDiagnostics, "unreadable-indirect-object",
                    "An active object retained incomplete syntax during cross-reference recovery.", entry.ObjectNumber);
        }
        cancellationToken.ThrowIfCancellationRequested();

        if (decryptor is null) {
            ThrowIfEncryptedXrefStream(map, cancellationToken);
        }

        // Every stream is decoded by now, so the limit no longer depends on their order.
        ThrowIfTooManyObjects(map, limits.GetMaxCompressedObjects(text.Length, text.Length + decodedStreamBudget.UsedBytes));

        ThrowIfParsingTimeExceeded(parseTimer, limits);

        repairReport = new PdfRepairReport(repairDiagnostics.AsReadOnly(), matches.Length);
        decodedStreamBytes = decodedStreamBudget.UsedBytes;
        int[] revisionOffsets = GetActiveRevisionOffsets(text, map, limits, parseTimer, cancellationToken);
        int revisionEntry = 0;
        foreach (var entry in map.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if ((revisionEntry++ & 127) == 0) ThrowIfParsingTimeExceeded(parseTimer, limits);
            if (entry.SourceOffset < 0 && parsedOffsets.TryGetValue(entry.ObjectNumber, out int offset)) entry.SourceOffset = offset;
            if (entry.SourceOffset < 0) continue;
            int revision = Array.BinarySearch(revisionOffsets, entry.SourceOffset);
            if (revision < 0) revision = ~revision;
            if (revision < revisionOffsets.Length) entry.SourceRevision = revision + 1;
        }
        ThrowIfParsingTimeExceeded(parseTimer, limits);
        return (map, trailerRaw);
    }

    internal static byte[] CopyBytes(ReadOnlyMemory<byte> source, int offset, int count,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var data = new byte[count];
        ReadOnlySpan<byte> bytes = source.Span.Slice(offset, count);
        const int chunkSize = 64 * 1024;
        for (int copied = 0; copied < count;) {
            cancellationToken.ThrowIfCancellationRequested();
            int chunk = Math.Min(chunkSize, count - copied);
            bytes.Slice(copied, chunk).CopyTo(data.AsSpan(copied));
            copied += chunk;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return data;
    }

    private static void ThrowIfParsingTimeExceeded(System.Diagnostics.Stopwatch timer, PdfReadLimits limits) {
        // Compare raw timer ticks with the limit converted once per check; Elapsed is built only to report a failure.
        if (timer.ElapsedTicks > ToStopwatchTicks(limits.MaxObjectParsingTime) && timer.Elapsed > limits.MaxObjectParsingTime) {
            throw PdfReadLimit.Exceeded(
                nameof(limits.MaxObjectParsingTime),
                (long)limits.MaxObjectParsingTime.TotalMilliseconds,
                (long)timer.Elapsed.TotalMilliseconds);
        }
    }

    private static long ToStopwatchTicks(TimeSpan duration) {
        long ticks = duration.Ticks;
        if (ticks <= 0) return 0;
        double stopwatchTicks = ticks * ((double)System.Diagnostics.Stopwatch.Frequency / TimeSpan.TicksPerSecond);
        return stopwatchTicks >= long.MaxValue ? long.MaxValue : (long)stopwatchTicks;
    }

    private static void HandleStructuralDefect(
        PdfParsingMode parsingMode,
        List<PdfRepairDiagnostic> diagnostics,
        string code,
        string message,
        int? objectNumber) {
        if (parsingMode == PdfParsingMode.Strict) {
            throw PdfInvalidFile.Create(code, message, objectNumber);
        }

        diagnostics.Add(new PdfRepairDiagnostic(code, message, objectNumber));
    }

    private static void ValidateActiveCrossReference(
        PdfByteContentText text,
        Dictionary<int, PdfIndirectObject> map,
        Dictionary<int, int> parsedOffsets,
        PdfParsingMode parsingMode,
        List<PdfRepairDiagnostic> diagnostics,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!TryGetLatestStartXrefOffset(text, out int activeOffset, cancellationToken)) {
            HandleStructuralDefect(
                parsingMode,
                diagnostics,
                "missing-start-xref",
                "The PDF has no readable startxref pointer; lenient parsing rebuilt the object index with a bounded indirect-object scan.",
                null);
            return;
        }

        if (TryParseClassicXrefTable(text, activeOffset, out _, out _, out _, out _, cancellationToken)) return;
        foreach (KeyValuePair<int, int> parsedOffset in parsedOffsets) {
            cancellationToken.ThrowIfCancellationRequested();
            if (parsedOffset.Value == activeOffset &&
                map.TryGetValue(parsedOffset.Key, out PdfIndirectObject? indirect) &&
                indirect.Value is PdfStream stream &&
                stream.Dictionary.Get<PdfName>("Type")?.Name == "XRef") {
                return;
            }
        }

        HandleStructuralDefect(
            parsingMode,
            diagnostics,
            "invalid-start-xref",
            "The active startxref pointer does not identify a readable xref table or xref stream; lenient parsing rebuilt the object index with a bounded indirect-object scan.",
            null);
    }

    private static bool DeclaredStreamLengthEndsAt(PdfByteContentText text, int dataStart, int byteLength, int endStream) {
        if (byteLength < 0 || dataStart > int.MaxValue - byteLength) {
            return false;
        }

        int position = dataStart + byteLength;
        if (position == endStream) {
            return true;
        }

        if (position < endStream && text[position] == '\r') position++;
        if (position < endStream && text[position] == '\n') position++;
        return position == endStream;
    }

    private static int GetRecoveredStreamLength(PdfByteContentText text, int dataStart, int endStream) {
        int dataEnd = endStream;
        if (dataEnd > dataStart && text[dataEnd - 1] == '\n') dataEnd--;
        if (dataEnd > dataStart && text[dataEnd - 1] == '\r') dataEnd--;
        return dataEnd - dataStart;
    }

    /// <summary>Finds the endstream that closes an object; stream data may contain the same bytes. Falls back to the first one.</summary>
    private static int FindEndStreamBeforeEndObject(PdfByteContentText text, int dataStart, int end, System.Threading.CancellationToken cancellationToken) {
        int first = IndexOfKeywordCancellable(text, "endstream", dataStart, end, cancellationToken);
        for (int current = first; current >= 0; current = IndexOfKeywordCancellable(text, "endstream", current + 9, end, cancellationToken)) {
            if (IsKeywordAt(text, "endobj", SkipWhitespaceAndComments(text, current + 9, end, cancellationToken), end)) return current;
        }
        return first;
    }

    private static bool IsInsideKnownStream(int offset, List<(int Start, int End)> ranges) {
        for (int i = ranges.Count - 1; i >= 0; i--) {
            if (offset >= ranges[i].Start && offset < ranges[i].End) return true;
            if (offset >= ranges[i].End) return false;
        }
        return false;
    }

}
