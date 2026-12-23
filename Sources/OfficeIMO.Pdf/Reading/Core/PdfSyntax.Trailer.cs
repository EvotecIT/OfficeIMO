namespace OfficeIMO.Pdf;

internal static partial class PdfSyntax {
    internal static PdfReference? ReadTrailerReference(
        string? trailerRaw,
        string key,
        PdfReadLimits? limits = null,
        CancellationToken cancellationToken = default) =>
        TryGetTrailerReference(trailerRaw, key, limits, out PdfReference reference, cancellationToken)
            ? reference
            : null;

    internal static bool TryGetTrailerReference(
        string? trailerRaw,
        string key,
        PdfReadLimits? limits,
        out PdfReference reference,
        CancellationToken cancellationToken = default) {
        reference = null!;
        cancellationToken.ThrowIfCancellationRequested();
        if (string.IsNullOrEmpty(trailerRaw) || string.IsNullOrWhiteSpace(key)) return false;
        int searchIndex = 0;
        PdfReadLimits effectiveLimits = limits ?? new PdfReadLimits();
        while (TryReadNextTrailerDictionary(trailerRaw!, ref searchIndex, effectiveLimits, out PdfDictionary dictionary, cancellationToken)) {
            if (dictionary.Items.TryGetValue(key, out PdfObject? value)) {
                if (value is PdfReference found) {
                    reference = CopyReference(found);
                    return true;
                }
                // A later trailer entry overrides the same key in every earlier revision.
                return false;
            }
        }
        return false;
    }

    /// <summary>Whether any parsed trailer dictionary in the chain has <paramref name="key"/>, whatever its value.</summary>
    internal static bool TrailerDeclaresKey(string? trailerRaw, string key, PdfReadLimits? limits, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (string.IsNullOrEmpty(trailerRaw)) return false;
        int searchIndex = 0;
        PdfReadLimits effectiveLimits = limits ?? new PdfReadLimits();
        while (TryReadNextTrailerDictionary(trailerRaw!, ref searchIndex, effectiveLimits, out PdfDictionary dictionary, cancellationToken)) {
            if (dictionary.Items.ContainsKey(key)) return true;
        }

        return false;
    }

    /// <summary>Parses the entries of a dictionary written without its enclosing angle brackets.</summary>
    internal static PdfDictionary ParseDictionaryEntries(string entries, PdfReadLimits? limits = null) => ParseDictionary(entries, limits);

    /// <summary>Reads up to three trailer references in one chain scan, retaining explicit non-reference overrides.</summary>
    internal static (PdfReference? First, PdfReference? Second, PdfReference? Third) ReadTrailerReferences(
        string? trailerRaw,
        string firstKey,
        string? secondKey,
        string? thirdKey,
        PdfReadLimits? limits,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (string.IsNullOrEmpty(trailerRaw) || string.IsNullOrWhiteSpace(firstKey)) return default;
        PdfReadLimits effectiveLimits = limits ?? new PdfReadLimits();
        PdfReference? first = null;
        PdfReference? second = null;
        PdfReference? third = null;
        bool foundFirst = false;
        bool foundSecond = string.IsNullOrWhiteSpace(secondKey);
        bool foundThird = string.IsNullOrWhiteSpace(thirdKey);
        int searchIndex = 0;
        while (TryReadNextTrailerDictionary(trailerRaw!, ref searchIndex, effectiveLimits, out PdfDictionary dictionary, cancellationToken)) {
            if (!foundFirst && dictionary.Items.TryGetValue(firstKey, out PdfObject? firstValue)) {
                foundFirst = true;
                first = firstValue as PdfReference;
            }
            if (!foundSecond && dictionary.Items.TryGetValue(secondKey!, out PdfObject? secondValue)) {
                foundSecond = true;
                second = secondValue as PdfReference;
            }
            if (!foundThird && dictionary.Items.TryGetValue(thirdKey!, out PdfObject? thirdValue)) {
                foundThird = true;
                third = thirdValue as PdfReference;
            }
            if (foundFirst && foundSecond && foundThird) break;
        }
        return (first is null ? null : CopyReference(first),
            second is null ? null : CopyReference(second),
            third is null ? null : CopyReference(third));
    }

    /// <summary>
    /// Parsed trailer dictionaries of one trailer chain string. Loading and preflight look up Root, Info and
    /// Encrypt in the same chain many times; each lookup reuses the dictionaries parsed under the same limits.
    /// The dictionaries stay private to this file, and callers receive copies of the references they find.
    /// </summary>
    private sealed class TrailerChainCache {
        // A chain has a handful of trailers and callers use one or two limit sets, so this stays small.
        private const int MaxEntries = 256;
        private readonly Dictionary<(int SearchIndex, int ObjectCharacters, int Tokens, int NestingDepth), (int Next, PdfDictionary? Dictionary)> _entries = new();

        internal bool TryGet(int searchIndex, PdfReadLimits limits, out (int Next, PdfDictionary? Dictionary) entry) {
            lock (_entries) {
                return _entries.TryGetValue(Key(searchIndex, limits), out entry);
            }
        }

        internal void Add(int searchIndex, PdfReadLimits limits, int next, PdfDictionary? dictionary) {
            lock (_entries) {
                if (_entries.Count >= MaxEntries) return;
                _entries[Key(searchIndex, limits)] = (next, dictionary);
            }
        }

        private static (int, int, int, int) Key(int searchIndex, PdfReadLimits limits) =>
            (searchIndex, limits.MaxObjectCharacters, limits.MaxTokensPerObject, limits.MaxObjectNestingDepth);
    }

    // Long chains are found by a table that follows their lifetime. Each entry of such a table costs the garbage
    // collector a handle to track, which shows when many small documents are read, so the thread keeps the last few
    // short chains itself instead.
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<string, TrailerChainCache> LongTrailerChains = new();
    private const int MaximumRecentTrailerCharacters = 2048;
    private const int RecentTrailerChainCount = 4;
    [ThreadStatic] private static (string? Raw, TrailerChainCache? Cache)[]? t_recentTrailerChains;
    [ThreadStatic] private static int t_nextRecentTrailerChain;

    private static TrailerChainCache GetTrailerChainCache(string raw) {
        if (raw.Length > MaximumRecentTrailerCharacters) return LongTrailerChains.GetValue(raw, static _ => new TrailerChainCache());
        (string? Raw, TrailerChainCache? Cache)[] recent = t_recentTrailerChains ??= new (string?, TrailerChainCache?)[RecentTrailerChainCount];
        foreach ((string? recentRaw, TrailerChainCache? recentCache) in recent) {
            if (ReferenceEquals(recentRaw, raw)) return recentCache!;
        }
        var cache = new TrailerChainCache();
        recent[t_nextRecentTrailerChain] = (raw, cache);
        t_nextRecentTrailerChain = (t_nextRecentTrailerChain + 1) % RecentTrailerChainCount;
        return cache;
    }

    private static PdfReference CopyReference(PdfReference reference) =>
        new PdfReference(reference.ObjectNumber, reference.Generation);

    private static bool TryReadNextTrailerDictionary(
        string raw,
        ref int searchIndex,
        PdfReadLimits limits,
        out PdfDictionary dictionary,
        CancellationToken cancellationToken) {
        dictionary = null!;
        cancellationToken.ThrowIfCancellationRequested();
        if (searchIndex >= raw.Length) return false;
        TrailerChainCache cache = GetTrailerChainCache(raw);
        if (cache.TryGet(searchIndex, limits, out (int Next, PdfDictionary? Dictionary) cached)) {
            if (cached.Dictionary is null) return false;
            dictionary = cached.Dictionary;
            searchIndex = cached.Next;
            return true;
        }

        int start = searchIndex;
        bool found = TryParseNextTrailerDictionary(raw, ref searchIndex, limits, out dictionary, cancellationToken);
        cache.Add(start, limits, searchIndex, found ? dictionary : null);
        return found;
    }

    private static bool TryParseNextTrailerDictionary(
        string raw,
        ref int searchIndex,
        PdfReadLimits limits,
        out PdfDictionary dictionary,
        CancellationToken cancellationToken) {
        dictionary = null!;
        int trailerIndex = IndexOfTrailerMarker(raw, searchIndex, cancellationToken);
        if (trailerIndex < 0) return false;
        int dictionaryStart = SkipWhitespaceAndComments(raw, trailerIndex + 7, raw.Length, cancellationToken);
        if (dictionaryStart > raw.Length - 2 ||
            raw[dictionaryStart] != '<' ||
            raw[dictionaryStart + 1] != '<') return false;
        int dictionaryEnd = FindDictEnd(raw, dictionaryStart, raw.Length, cancellationToken);
        if (dictionaryEnd <= dictionaryStart ||
            dictionaryEnd - dictionaryStart - 2 > limits.MaxObjectCharacters) return false;
        try {
            dictionary = ParseDictionary(
                PdfEncoding.StringSliceCancellable(raw, dictionaryStart + 2, dictionaryEnd - dictionaryStart - 2, cancellationToken),
                limits,
                cancellationToken: cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            searchIndex = dictionaryEnd;
            return true;
        } catch (Exception exception) when (exception is not OutOfMemoryException && exception is not OperationCanceledException) {
            return false;
        }
    }

    private static int IndexOfTrailerMarker(string raw, int searchIndex, CancellationToken cancellationToken) {
        const string marker = "trailer";
        const int window = 65536;
        for (int index = searchIndex; index < raw.Length; index += window) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(raw.Length - index, window + marker.Length - 1);
            int found = raw.IndexOf(marker, index, count, StringComparison.OrdinalIgnoreCase);
            if (found >= 0) return found;
        }
        return -1;
    }

    private static int LastIndexOfTrailerMarker<TText>(TText raw, string marker, bool ignoreCase,
        CancellationToken cancellationToken) where TText : struct, IPdfContentText {
        const int window = 65536;
        for (int end = raw.Length; end > 0; end -= window) {
            cancellationToken.ThrowIfCancellationRequested();
            int start = Math.Max(0, end - window - marker.Length + 1);
            int found = raw.LastIndexOf(marker, start, end - start, ignoreCase);
            if (found >= 0) return found;
        }
        return -1;
    }

    internal static byte[]? ReadPermanentTrailerIdentifier(string trailerRaw) {
        string entry = PdfIncrementalObjectWriter.ReadTrailerIdEntry(trailerRaw);
        if (string.IsNullOrWhiteSpace(entry)) return null;
        try {
            PdfDictionary dictionary = ParseDictionary("<<" + entry + ">>");
            if (dictionary.Get<PdfArray>("ID") is PdfArray identifiers &&
                identifiers.Items.Count > 0 && identifiers.Items[0] is PdfStringObj permanent) {
                return (byte[])permanent.RawBytes.Clone();
            }
        } catch {
            // A malformed optional identifier is not allowed to block an otherwise safe rewrite.
        }
        return null;
    }

    private static string GetActiveTrailerRaw(
        PdfByteContentText text,
        Dictionary<int, PdfIndirectObject> map,
        Dictionary<int, int> parsedOffsets,
        PdfReadLimits limits,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (TryGetLatestStartXrefOffset(text, out int activeXrefOffset, cancellationToken)) {
            if (TryGetTrailerChainRaw(text, map, parsedOffsets, activeXrefOffset, limits, out string trailerRaw, cancellationToken)) {
                return trailerRaw;
            }
        }

        int trailerIdx = LastIndexOfTrailerMarker(text, "trailer", ignoreCase: true, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return trailerIdx >= 0
            ? SafeSliceCancellable(text, trailerIdx, text.Length - trailerIdx, limits.MaxObjectCharacters, cancellationToken)
            : string.Empty;
    }

    /// <summary>Joins the trailers of the active chain, newest first, across tables and cross-reference streams.</summary>
    private static bool TryGetTrailerChainRaw(
        PdfByteContentText text,
        Dictionary<int, PdfIndirectObject> map,
        Dictionary<int, int> parsedOffsets,
        int activeXrefOffset,
        PdfReadLimits limits,
        out string trailerRaw,
        CancellationToken cancellationToken) {
        trailerRaw = string.Empty;
        Dictionary<int, PdfDictionary>? streamsByOffset = null;
        var trailers = new List<string>();
        var visited = new HashSet<int>();
        int? offset = activeXrefOffset;
        while (offset.HasValue && visited.Count < limits.MaxRevisions) {
            cancellationToken.ThrowIfCancellationRequested();
            int current = SkipXrefPadding(text, offset.Value);
            if (!visited.Add(current)) break;
            if (TryParseClassicXrefTable(text, current, out _, out int? previousOffset, out string currentTrailerRaw, out int? xrefStreamOffset, cancellationToken)) {
                if (!string.IsNullOrWhiteSpace(currentTrailerRaw)) trailers.Add(currentTrailerRaw);
                if (xrefStreamOffset.HasValue && Streams().TryGetValue(xrefStreamOffset.Value, out PdfDictionary? hybrid)) {
                    trailers.Add(BuildXrefStreamTrailerRaw(hybrid, cancellationToken));
                }
                offset = previousOffset;
            } else if (Streams().TryGetValue(current, out PdfDictionary? dictionary)) {
                trailers.Add(BuildXrefStreamTrailerRaw(dictionary, cancellationToken));
                offset = GetPreviousXrefOffset(dictionary);
            } else {
                break;
            }
        }

        if (trailers.Count == 0) return false;
        cancellationToken.ThrowIfCancellationRequested();
        trailerRaw = JoinTrailerParts(trailers, "\n", cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return true;

        Dictionary<int, PdfDictionary> Streams() {
            if (streamsByOffset is not null) return streamsByOffset;
            streamsByOffset = new Dictionary<int, PdfDictionary>();
            foreach (var entry in map.Values) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!parsedOffsets.TryGetValue(entry.ObjectNumber, out int parsedOffset) || IsUnbuiltWithOtherType(entry, "XRef")) continue;
                PdfDictionary? dictionary = entry.Value is PdfStream stream ? stream.Dictionary : entry.Value as PdfDictionary;
                if (dictionary?.Get<PdfName>("Type")?.Name == "XRef") streamsByOffset[parsedOffset] = dictionary;
            }
            return streamsByOffset;
        }
    }

    private static string BuildXrefStreamTrailerRaw(PdfDictionary dictionary, CancellationToken cancellationToken) {
        var parts = new List<string>();
        AppendTrailerEntry(parts, dictionary, "Size", cancellationToken);
        AppendTrailerEntry(parts, dictionary, "Root", cancellationToken);
        AppendTrailerEntry(parts, dictionary, "Info", cancellationToken);
        AppendTrailerEntry(parts, dictionary, "ID", cancellationToken);
        AppendTrailerEntry(parts, dictionary, "Encrypt", cancellationToken);
        AppendTrailerEntry(parts, dictionary, "Prev", cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return JoinTrailerParts(parts, " ", cancellationToken, "trailer\n<< ", " >>");
    }

    private static void AppendTrailerEntry(List<string> parts, PdfDictionary dictionary, string key, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (dictionary.Items.TryGetValue(key, out PdfObject? value) &&
            TryFormatTrailerValue(value, out string? formatted, cancellationToken)) {
            parts.Add(JoinTrailerParts(new List<string> { "/", key, " ", formatted ?? string.Empty }, string.Empty, cancellationToken));
        }
    }

    private static bool TryFormatTrailerValue(PdfObject value, out string? formatted, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        switch (value) {
            case PdfReference reference:
                formatted = reference.ObjectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) + " " +
                    reference.Generation.ToString(System.Globalization.CultureInfo.InvariantCulture) + " R";
                return true;
            case PdfNumber number:
                formatted = number.Value.ToString(System.Globalization.CultureInfo.InvariantCulture);
                return true;
            case PdfName name:
                formatted = JoinTrailerParts(new List<string> { "/", name.Name }, string.Empty, cancellationToken);
                return true;
            case PdfStringObj text:
                formatted = PdfSyntaxEscaper.HexString(text.RawBytes, cancellationToken);
                return true;
            case PdfArray array:
                var items = new List<string>();
                foreach (PdfObject item in array.Items) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!TryFormatTrailerValue(item, out string? itemText, cancellationToken)) {
                        formatted = null;
                        return false;
                    }

                    if (itemText is null) {
                        formatted = null;
                        return false;
                    }

                    items.Add(itemText);
                }

                formatted = JoinTrailerParts(items, " ", cancellationToken, "[", "]");
                return true;
            case PdfNull:
                formatted = "null";
                return true;
            default:
                formatted = null;
                return false;
        }
    }

    private static string JoinTrailerParts(List<string> parts, string separator,
        CancellationToken cancellationToken, string prefix = "", string suffix = "") {
        var result = new System.Text.StringBuilder();
        result.Append(prefix);
        for (int partIndex = 0; partIndex < parts.Count; partIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (partIndex > 0) result.Append(separator);
            string part = parts[partIndex];
            for (int offset = 0; offset < part.Length; offset += 65536) {
                cancellationToken.ThrowIfCancellationRequested();
                result.Append(part, offset, Math.Min(65536, part.Length - offset));
            }
        }
        result.Append(suffix);
        return PdfEncoding.StringBuilderToStringCancellable(result, 0, result.Length, cancellationToken);
    }

}
