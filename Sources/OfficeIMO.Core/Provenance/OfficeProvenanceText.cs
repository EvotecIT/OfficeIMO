#if NET8_0_OR_GREATER
using System.Buffers;
#endif
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Provenance;

internal static class OfficeProvenanceText {
    private static readonly byte[] BeginDelimiter = Encoding.ASCII.GetBytes("-----BEGIN C2PA MANIFEST-----");
    private static readonly byte[] EndDelimiter = Encoding.ASCII.GetBytes("-----END C2PA MANIFEST-----");
    private static readonly byte[] WrapperMagic = Encoding.ASCII.GetBytes("C2PATXT\0");
    private static readonly byte[] DataUriPrefix = Encoding.ASCII.GetBytes("data:application/c2pa;base64,");

    internal static bool HasStructuredDelimiter(byte[] data, CancellationToken cancellationToken = default) =>
        IndexOf(data, BeginDelimiter, 0, cancellationToken) >= 0;

    internal static bool HasUnstructuredWrapperPrefix(
        byte[] data,
        int maximumContainerEntries,
        CancellationToken cancellationToken = default) {
        int offset = 0;
        int candidateCount = 0;
        while (offset < data.Length) {
            if ((offset & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (!TryReadCodePoint(data, offset, out int codePoint, out int prefixBytes) || codePoint != 0xFEFF) { offset++; continue; }
            if (++candidateCount > maximumContainerEntries) {
                throw new OfficeLimitExceededException("provenance", "MaxContainerEntries", maximumContainerEntries, message: "Text provenance wrapper detection exceeds the configured container-entry limit.");
            }
            int cursor = offset + prefixBytes;
            bool matches = true;
            for (int index = 0; index < WrapperMagic.Length; index++) {
                if (!TryReadCodePoint(data, cursor, out int selector, out int selectorBytes) ||
                    !TrySelectorToByte(selector, out byte value) || value != WrapperMagic[index]) {
                    matches = false;
                    break;
                }
                cursor += selectorBytes;
            }
            if (matches) return true;
            offset += prefixBytes;
        }
        return false;
    }

    internal static void Inspect(byte[] data, OfficeProvenanceOptions options, OfficeProvenanceContext context) {
        var evidence = new List<(int Offset, OfficeProvenanceEvidence Evidence)>();
        StructuredBlock[] structuredBlocks = FindStructuredBlocks(
            data, options.MaxManifestBytes, options.MaxContainerEntries, options.CancellationToken).ToArray();
        TextWrapper[] wrappers = FindWrappers(
            data, options.MaxManifestBytes, options.MaxContainerEntries, includeInvalid: true, options.CancellationToken).ToArray();
        bool carrierSetIsValid = structuredBlocks.Length + wrappers.Length <= 1;
        foreach (StructuredBlock block in structuredBlocks) {
            evidence.Add((block.Start, new OfficeProvenanceEvidence(
                block.IsExternal ? OfficeProvenanceCarrierKind.C2paExternalManifest : OfficeProvenanceCarrierKind.C2paManifest,
                $"Text/C2PA@{block.Start}",
                carrierSetIsValid && block.IsValid,
                block.ManifestLength,
                block.ExternalUri)));
        }
        foreach (TextWrapper wrapper in wrappers) {
            evidence.Add((wrapper.Start, new OfficeProvenanceEvidence(
                OfficeProvenanceCarrierKind.C2paManifest,
                $"Text/C2PATextManifestWrapper@{wrapper.Start}",
                carrierSetIsValid && wrapper.IsValid,
                wrapper.ManifestLength)));
        }
        foreach ((int _, OfficeProvenanceEvidence item) in evidence.OrderBy(item => item.Offset)) context.Add(item);
        if (!carrierSetIsValid) context.Diagnostics.Add("The text contains multiple or competing C2PA manifest carriers.");
    }

    internal static byte[] Remove(byte[] data, OfficeProvenanceRemovalOptions options, List<OfficeProvenanceChange> changes) {
        if (!options.RemoveC2paManifests && !options.RemoveExternalC2paReferences) {
            return OfficeProvenanceBinary.CloneForOutput(data, options.EffectiveMaxOutputBytes);
        }
        var candidates = new List<(int Offset, RemovalRange Range, OfficeProvenanceChange Change)>();
        StructuredBlock[] structuredBlocks = FindStructuredBlocks(
            data, options.Limits.MaxManifestBytes, options.Limits.MaxContainerEntries, options.Limits.CancellationToken).ToArray();
        TextWrapper[] wrappers = FindWrappers(
            data, options.Limits.MaxManifestBytes, options.Limits.MaxContainerEntries, includeInvalid: true,
            options.Limits.CancellationToken).ToArray();
        bool carrierSetIsValid = structuredBlocks.Length + wrappers.Length <= 1;
        foreach (StructuredBlock block in structuredBlocks) {
            bool requested = block.IsExternal ? options.RemoveExternalC2paReferences : options.RemoveC2paManifests;
            if (!requested || (!(carrierSetIsValid && block.IsValid) && options.RequireStructurallyValidCarrier)) continue;
            candidates.Add((block.Start, new RemovalRange(block.LineStart, block.LineEnd - block.LineStart), new OfficeProvenanceChange(
                block.IsExternal ? OfficeProvenanceCarrierKind.C2paExternalManifest : OfficeProvenanceCarrierKind.C2paManifest,
                $"Text/C2PA@{block.Start}",
                block.LineEnd - block.LineStart)));
        }
        if (options.RemoveC2paManifests) {
            foreach (TextWrapper wrapper in wrappers) {
                if (!(carrierSetIsValid && wrapper.IsValid) && options.RequireStructurallyValidCarrier) continue;
                candidates.Add((wrapper.Start, new RemovalRange(wrapper.Start, wrapper.End - wrapper.Start), new OfficeProvenanceChange(
                    OfficeProvenanceCarrierKind.C2paManifest,
                    $"Text/C2PATextManifestWrapper@{wrapper.Start}",
                    wrapper.End - wrapper.Start)));
            }
        }
        if (candidates.Count == 0) return OfficeProvenanceBinary.CloneForOutput(data, options.EffectiveMaxOutputBytes);
        candidates.Sort((left, right) => left.Offset.CompareTo(right.Offset));
        foreach ((int _, RemovalRange _, OfficeProvenanceChange change) in candidates) changes.Add(change);
        int expectedLength = data.Length;
        int offset = 0;
        foreach ((int _, RemovalRange range, OfficeProvenanceChange _) in candidates) {
            if (range.Start < offset) continue;
            expectedLength -= range.Length;
            offset = range.Start + range.Length;
        }
        using var output = new OfficeProvenanceBoundedMemoryStream(options.EffectiveMaxOutputBytes, expectedLength);
        offset = 0;
        foreach ((int _, RemovalRange range, OfficeProvenanceChange _) in candidates) {
            if (range.Start < offset) continue;
            output.Write(data, offset, range.Start - offset);
            offset = range.Start + range.Length;
        }
        output.Write(data, offset, data.Length - offset);
        return output.ToArray();
    }

    private static IEnumerable<StructuredBlock> FindStructuredBlocks(
        byte[] data,
        long maximumManifestBytes,
        int maximumContainerEntries,
        CancellationToken cancellationToken) {
        int search = 0;
        int pendingEnd = -1;
        int nextBegin = -2;
        int nextEnd = -2;
        int cachedLineStart = -1;
        int cachedLineContentEnd = -1;
        int cachedPrefixStart = -1;
        int delimiterCount = 0;
        while (search < data.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            if (nextBegin == -2 || nextBegin >= 0 && nextBegin < search) {
                nextBegin = IndexOf(data, BeginDelimiter, search, cancellationToken);
            }
            if (nextEnd == -2 || nextEnd >= 0 && nextEnd < search) {
                nextEnd = FindStandaloneDelimiter(data, EndDelimiter, search, cancellationToken);
            }
            int begin = nextBegin;
            int orphanEnd = nextEnd;
            if (orphanEnd >= 0 && (begin < 0 || orphanEnd < begin)) {
                if (++delimiterCount > maximumContainerEntries) {
                    throw new OfficeLimitExceededException("provenance", "MaxContainerEntries", maximumContainerEntries, message: "The structured text exceeds the configured container-entry limit.");
                }
                int orphanLineStart = FindLineStart(data, orphanEnd, cancellationToken);
                int orphanLineEnd = FindLineEndIncludingTerminator(
                    data, orphanEnd + EndDelimiter.Length, cancellationToken);
                yield return new StructuredBlock(orphanEnd, orphanLineStart, orphanLineEnd, false, false, 0L, null);
                search = orphanEnd + EndDelimiter.Length;
                continue;
            }
            if (begin < 0) yield break;
            if (++delimiterCount > maximumContainerEntries) {
                throw new OfficeLimitExceededException("provenance", "MaxContainerEntries", maximumContainerEntries, message: "The structured text exceeds the configured container-entry limit.");
            }
            if (begin < cachedLineStart || begin >= cachedLineContentEnd) {
                cachedLineStart = FindLineStart(data, begin, cancellationToken);
                cachedLineContentEnd = FindLineEnd(data, begin + BeginDelimiter.Length, cancellationToken);
                cachedPrefixStart = cachedLineStart;
                while (cachedPrefixStart < cachedLineContentEnd && IsHorizontalWhitespace(data[cachedPrefixStart])) {
                    if ((cachedPrefixStart & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                    cachedPrefixStart++;
                }
            }
            if (TryReadSingleLineBlock(
                data,
                begin,
                cachedLineStart,
                cachedLineContentEnd,
                cachedPrefixStart,
                maximumManifestBytes,
                maximumContainerEntries,
                cancellationToken,
                out StructuredBlock? singleLineBlock)) {
                yield return singleLineBlock!;
                search = Math.Max(singleLineBlock!.LineEnd, begin + BeginDelimiter.Length);
                continue;
            }
            if (!IsStandaloneDelimiter(data, begin, BeginDelimiter.Length, cancellationToken)) {
                search = begin + BeginDelimiter.Length;
                continue;
            }
            int contentStart = begin + BeginDelimiter.Length;
            int end = pendingEnd >= contentStart
                ? pendingEnd
                : orphanEnd;
            if (end < 0) {
                int unmatchedLineStart = FindLineStart(data, begin, cancellationToken);
                int unmatchedLineEnd = FindLineEndIncludingTerminator(
                    data, begin + BeginDelimiter.Length, cancellationToken);
                yield return new StructuredBlock(begin, unmatchedLineStart, unmatchedLineEnd, false, false, 0L, null);
                yield break;
            }
            int newerBegin = FindStandaloneDelimiter(data, BeginDelimiter, contentStart, cancellationToken);
            if (newerBegin >= 0 && newerBegin < end) {
                int nestedLineStart = FindLineStart(data, begin, cancellationToken);
                int nestedLineEnd = FindLineEndIncludingTerminator(
                    data, begin + BeginDelimiter.Length, cancellationToken);
                yield return new StructuredBlock(begin, nestedLineStart, nestedLineEnd, false, false, 0L, null);
                pendingEnd = end;
                search = newerBegin;
                continue;
            }
            pendingEnd = -1;
            int contentEnd = end;
            while (contentStart < contentEnd && IsAsciiWhitespace(data[contentStart])) {
                if ((contentStart & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                contentStart++;
            }
            while (contentEnd > contentStart && IsAsciiWhitespace(data[contentEnd - 1])) {
                if ((contentEnd & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                contentEnd--;
            }
            ParseStructuredValue(
                data,
                contentStart,
                contentEnd,
                maximumManifestBytes,
                maximumContainerEntries,
                cancellationToken,
                out bool external,
                out bool valid,
                out long manifestLength,
                out string? externalUri);
            int lineStart = FindLineStart(data, begin, cancellationToken);
            int lineEnd = FindLineEndIncludingTerminator(data, end + EndDelimiter.Length, cancellationToken);
            yield return new StructuredBlock(begin, lineStart, lineEnd, external, valid, manifestLength, externalUri);
            search = end + EndDelimiter.Length;
        }
    }

    private static bool TryReadSingleLineBlock(
        byte[] data,
        int begin,
        int lineStart,
        int lineContentEnd,
        int prefixStart,
        long maximumManifestBytes,
        int maximumContainerEntries,
        CancellationToken cancellationToken,
        out StructuredBlock? block) {
        block = null;
        int contentStart = begin + BeginDelimiter.Length;

        int prefixEnd = begin;
        while (prefixEnd > prefixStart && IsHorizontalWhitespace(data[prefixEnd - 1])) {
            if ((prefixEnd & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            prefixEnd--;
        }
        int prefixLength = prefixEnd - prefixStart;

        if (prefixLength == 0 || !IsSupportedCommentPrefix(data, prefixStart, prefixLength)) return false;
        int end = IndexOfBefore(data, EndDelimiter, contentStart, lineContentEnd, cancellationToken);
        bool hasSameLineEnd = end >= contentStart;
        int suffixStart = hasSameLineEnd ? end + EndDelimiter.Length : lineContentEnd;
        while (suffixStart < lineContentEnd && IsHorizontalWhitespace(data[suffixStart])) {
            if ((suffixStart & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            suffixStart++;
        }
        int suffixEnd = lineContentEnd;
        while (suffixEnd > suffixStart && IsHorizontalWhitespace(data[suffixEnd - 1])) {
            if ((suffixEnd & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            suffixEnd--;
        }

        if (!IsSupportedCommentEnvelope(data, prefixStart, prefixLength, suffixStart, suffixEnd - suffixStart)) {
            return false;
        }

        int lineEnd = FindLineEndIncludingTerminator(data, lineContentEnd, cancellationToken);
        if (!hasSameLineEnd) {
            block = new StructuredBlock(begin, lineStart, lineEnd, false, false, 0L, null);
            return true;
        }

        int nestedBegin = IndexOf(data, BeginDelimiter, contentStart, cancellationToken);
        bool nested = nestedBegin >= contentStart && nestedBegin < end;
        int valueStart = contentStart;
        int valueEnd = end;
        while (valueStart < valueEnd && IsHorizontalWhitespace(data[valueStart])) {
            if ((valueStart & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            valueStart++;
        }
        while (valueEnd > valueStart && IsHorizontalWhitespace(data[valueEnd - 1])) {
            if ((valueEnd & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            valueEnd--;
        }
        ParseStructuredValue(
            data,
            valueStart,
            valueEnd,
            maximumManifestBytes,
            maximumContainerEntries,
            cancellationToken,
            out bool external,
            out bool valid,
            out long manifestLength,
            out string? externalUri);
        block = new StructuredBlock(begin, lineStart, lineEnd, external, valid && !nested, manifestLength, externalUri);
        return true;
    }

    private static bool IsSupportedCommentEnvelope(
        byte[] data,
        int prefixStart,
        int prefixLength,
        int suffixStart,
        int suffixLength) {
        if (IsLineCommentPrefix(data, prefixStart, prefixLength)) {
            return suffixLength == 0;
        }
        if (MatchesAscii(data, prefixStart, prefixLength, "/*")) {
            return MatchesAscii(data, suffixStart, suffixLength, "*/");
        }
        if (MatchesAscii(data, prefixStart, prefixLength, "<!--")) {
            return MatchesAscii(data, suffixStart, suffixLength, "-->");
        }
        if (MatchesAscii(data, prefixStart, prefixLength, "<#")) {
            return MatchesAscii(data, suffixStart, suffixLength, "#>");
        }
        return false;
    }

    private static bool IsLineCommentPrefix(byte[] data, int start, int length) =>
        MatchesAscii(data, start, length, "#") ||
        MatchesAscii(data, start, length, "//") ||
        MatchesAscii(data, start, length, "--") ||
        MatchesAscii(data, start, length, ";") ||
        MatchesAscii(data, start, length, "%") ||
        MatchesAscii(data, start, length, "'") ||
        MatchesAscii(data, start, length, "::") ||
        MatchesAsciiIgnoreCase(data, start, length, "REM");

    private static bool IsSupportedCommentPrefix(byte[] data, int start, int length) =>
        IsLineCommentPrefix(data, start, length) ||
        MatchesAscii(data, start, length, "/*") ||
        MatchesAscii(data, start, length, "<!--") ||
        MatchesAscii(data, start, length, "<#");

    private static bool MatchesAscii(byte[] data, int offset, int length, string value) {
        if (length != value.Length) return false;
        for (int index = 0; index < length; index++) {
            if (data[offset + index] != (byte)value[index]) return false;
        }
        return true;
    }

    private static bool MatchesAsciiIgnoreCase(byte[] data, int offset, int length, string value) {
        if (length != value.Length) return false;
        for (int index = 0; index < length; index++) {
            byte actual = data[offset + index];
            byte expected = (byte)value[index];
            if (actual >= (byte)'a' && actual <= (byte)'z') actual = (byte)(actual - 32);
            if (expected >= (byte)'a' && expected <= (byte)'z') expected = (byte)(expected - 32);
            if (actual != expected) return false;
        }
        return true;
    }

    private static void ParseStructuredValue(
        byte[] data,
        int contentStart,
        int contentEnd,
        long maximumManifestBytes,
        int maximumContainerEntries,
        CancellationToken cancellationToken,
        out bool external,
        out bool valid,
        out long manifestLength,
        out string? externalUri) {
        int valueLength = contentEnd - contentStart;
        external = false;
        valid = false;
        manifestLength = 0;
        externalUri = null;
        cancellationToken.ThrowIfCancellationRequested();
        if (StartsWith(data, contentStart, valueLength, DataUriPrefix)) {
            int base64Offset = contentStart + DataUriPrefix.Length;
            int base64Length = contentEnd - base64Offset;
            if (base64Length > GetMaximumBase64Length(maximumManifestBytes)) {
                throw OfficeProvenanceLimitException.Create("MaxManifestBytes", maximumManifestBytes, "The structured-text manifest exceeds the configured manifest limit.");
            }
            try {
#if NET8_0_OR_GREATER
                int maximumDecodedLength = checked((base64Length / 4) * 3 + 3);
                char[] encoded = ArrayPool<char>.Shared.Rent(base64Length);
                byte[] manifest = ArrayPool<byte>.Shared.Rent(maximumDecodedLength);
                try {
                    for (int index = 0; index < base64Length; index++) encoded[index] = (char)data[base64Offset + index];
                    if (!OfficeBase64.TryFromBase64Chars(
                        new ReadOnlySpan<char>(encoded, 0, base64Length), manifest, out int decodedLength)) return;
                    manifestLength = decodedLength;
                    if (decodedLength > maximumManifestBytes) {
                        throw OfficeProvenanceLimitException.Create("MaxManifestBytes", maximumManifestBytes, "The structured-text manifest exceeds the configured manifest limit.");
                    }
                    valid = OfficeC2paManifestStore.IsValid(
                        manifest, 0, decodedLength, maximumManifestBytes, maximumContainerEntries, out _);
                } finally {
                    ArrayPool<byte>.Shared.Return(manifest, clearArray: true);
                    ArrayPool<char>.Shared.Return(encoded, clearArray: true);
                }
#else
                string encoded = Encoding.ASCII.GetString(data, base64Offset, base64Length);
                byte[] manifest = OfficeBase64.FromBase64String(encoded);
                manifestLength = manifest.Length;
                if (manifest.LongLength > maximumManifestBytes) {
                    throw OfficeProvenanceLimitException.Create("MaxManifestBytes", maximumManifestBytes, "The structured-text manifest exceeds the configured manifest limit.");
                }
                valid = OfficeC2paManifestStore.IsValid(
                    manifest, 0, manifest.Length, maximumManifestBytes, maximumContainerEntries, out _);
#endif
            } catch (FormatException) {
                valid = false;
            }
        } else if (valueLength > 0) {
            try {
                string value = OfficeProvenanceBinary.DecodeUtf8(data, contentStart, valueLength).Trim();
                if (Uri.TryCreate(value, UriKind.Absolute, out Uri? uri) &&
                    (uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps)) {
                    external = true;
                    valid = true;
                    externalUri = uri.AbsoluteUri;
                }
            } catch (DecoderFallbackException) {
                valid = false;
            }
        }
    }

    private static long GetMaximumBase64Length(long maximumDecodedBytes) {
        long groups = maximumDecodedBytes / 3L + (maximumDecodedBytes % 3L == 0L ? 0L : 1L);
        return groups > long.MaxValue / 4L ? long.MaxValue : groups * 4L;
    }

    private static IEnumerable<TextWrapper> FindWrappers(
        byte[] data,
        long maximumManifestBytes,
        int maximumContainerEntries,
        bool includeInvalid,
        CancellationToken cancellationToken) {
        int offset = 0;
        int selectorCount = 0;
        while (offset < data.Length) {
            if ((offset & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (!TryReadCodePoint(data, offset, out int codePoint, out int prefixBytes) || codePoint != 0xFEFF) { offset++; continue; }
            int selectorOffset = offset + prefixBytes;
            var decoded = new List<byte>();
            int cursor = selectorOffset;
            long maximumBufferedBytes = maximumManifestBytes > long.MaxValue - 13L
                ? long.MaxValue
                : maximumManifestBytes + 13L;
            bool exceededLimit = false;
            while (TryReadCodePoint(data, cursor, out int selector, out int selectorBytes) && TrySelectorToByte(selector, out byte value)) {
                if ((selectorCount & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (++selectorCount > maximumContainerEntries) {
                    throw new OfficeLimitExceededException("provenance", "MaxContainerEntries", maximumContainerEntries, message: "Text provenance wrappers exceed the configured container entry limit.");
                }
                if (decoded.Count < maximumBufferedBytes && decoded.Count < int.MaxValue) decoded.Add(value);
                else exceededLimit = true;
                cursor += selectorBytes;
            }
            bool hasMagic = decoded.Count >= WrapperMagic.Length;
            for (int index = 0; hasMagic && index < WrapperMagic.Length; index++) hasMagic = decoded[index] == WrapperMagic[index];
            if (!hasMagic) { offset += prefixBytes; continue; }
            if (exceededLimit) {
                throw OfficeProvenanceLimitException.Create("MaxManifestBytes", null, "The variation-selector manifest exceeds the configured manifest limit.");
            }
            bool valid = false;
            long manifestLength = 0;
            if (decoded.Count >= 13 && decoded[8] == 1) {
                uint declared = ((uint)decoded[9] << 24) | ((uint)decoded[10] << 16) | ((uint)decoded[11] << 8) | decoded[12];
                manifestLength = declared;
                if (declared > maximumManifestBytes) {
                    throw OfficeProvenanceLimitException.Create("MaxManifestBytes", maximumManifestBytes, "The variation-selector manifest exceeds the configured manifest limit.");
                }
                if (declared <= maximumManifestBytes && decoded.Count == 13L + declared) {
                    byte[] manifest = decoded.GetRange(13, (int)declared).ToArray();
                    valid = OfficeC2paManifestStore.IsValid(
                        manifest, 0, manifest.Length, maximumManifestBytes, maximumContainerEntries, out _);
                }
            }
            if (valid || includeInvalid) yield return new TextWrapper(offset, cursor, valid, manifestLength);
            offset = Math.Max(cursor, offset + prefixBytes);
        }
    }

    private static bool TryReadCodePoint(byte[] data, int offset, out int codePoint, out int bytes) {
        codePoint = 0; bytes = 0;
        if (offset < 0 || offset >= data.Length) return false;
        byte first = data[offset];
        if (first < 0x80) { codePoint = first; bytes = 1; return true; }
        int count; int value;
        if ((first & 0xE0) == 0xC0) { count = 2; value = first & 0x1F; }
        else if ((first & 0xF0) == 0xE0) { count = 3; value = first & 0x0F; }
        else if ((first & 0xF8) == 0xF0) { count = 4; value = first & 0x07; }
        else return false;
        if (count > data.Length - offset) return false;
        for (int index = 1; index < count; index++) {
            byte continuation = data[offset + index];
            if ((continuation & 0xC0) != 0x80) return false;
            value = (value << 6) | (continuation & 0x3F);
        }
        if ((count == 2 && value < 0x80) || (count == 3 && value < 0x800) || (count == 4 && value < 0x10000) ||
            value > 0x10FFFF || (value >= 0xD800 && value <= 0xDFFF)) return false;
        codePoint = value; bytes = count; return true;
    }

    private static bool TrySelectorToByte(int codePoint, out byte value) {
        if (codePoint >= 0xFE00 && codePoint <= 0xFE0F) { value = (byte)(codePoint - 0xFE00); return true; }
        if (codePoint >= 0xE0100 && codePoint <= 0xE01EF) { value = (byte)(codePoint - 0xE0100 + 16); return true; }
        value = 0; return false;
    }

    private static int IndexOf(byte[] data, byte[] pattern, int start, CancellationToken cancellationToken) {
        for (int offset = Math.Max(0, start); offset <= data.Length - pattern.Length; offset++) {
            if ((offset & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            int index = 0;
            while (index < pattern.Length && data[offset + index] == pattern[index]) index++;
            if (index == pattern.Length) return offset;
        }
        return -1;
    }

    private static int IndexOfBefore(
        byte[] data,
        byte[] pattern,
        int start,
        int endExclusive,
        CancellationToken cancellationToken) {
        for (int offset = Math.Max(0, start); offset <= endExclusive - pattern.Length; offset++) {
            if ((offset & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            int index = 0;
            while (index < pattern.Length && data[offset + index] == pattern[index]) index++;
            if (index == pattern.Length) return offset;
        }
        return -1;
    }

    private static int FindStandaloneDelimiter(
        byte[] data,
        byte[] delimiter,
        int start,
        CancellationToken cancellationToken) {
        int search = start;
        while (search < data.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int offset = IndexOf(data, delimiter, search, cancellationToken);
            if (offset < 0) return -1;
            if (IsStandaloneDelimiter(data, offset, delimiter.Length, cancellationToken)) return offset;
            search = offset + delimiter.Length;
        }
        return -1;
    }

    private static bool StartsWith(byte[] data, int offset, int available, byte[] pattern) {
        if (pattern.Length > available || offset < 0 || offset > data.Length - pattern.Length) return false;
        for (int index = 0; index < pattern.Length; index++) if (data[offset + index] != pattern[index]) return false;
        return true;
    }

    private static bool IsAsciiWhitespace(byte value) => value is 0x09 or 0x0A or 0x0D or 0x20;
    private static int FindLineStart(byte[] data, int offset, CancellationToken cancellationToken) {
        while (offset > 0 && data[offset - 1] != 0x0A && data[offset - 1] != 0x0D) {
            if ((offset & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            offset--;
        }
        return offset;
    }
    private static int FindLineEndIncludingTerminator(
        byte[] data,
        int offset,
        CancellationToken cancellationToken) {
        offset = FindLineEnd(data, offset, cancellationToken);
        if (offset >= data.Length) return offset;
        if (data[offset] == 0x0D && offset + 1 < data.Length && data[offset + 1] == 0x0A) return offset + 2;
        return offset + 1;
    }
    private static int FindLineEnd(byte[] data, int offset, CancellationToken cancellationToken) {
        while (offset < data.Length && data[offset] != 0x0A && data[offset] != 0x0D) {
            if ((offset & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            offset++;
        }
        return offset;
    }
    private static bool IsStandaloneDelimiter(
        byte[] data,
        int offset,
        int length,
        CancellationToken cancellationToken) {
        for (int index = offset - 1; index >= 0 && data[index] != 0x0A && data[index] != 0x0D; index--) {
            if ((index & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (!IsHorizontalWhitespace(data[index])) return false;
        }
        int cursor = offset + length;
        while (cursor < data.Length && data[cursor] != 0x0A && data[cursor] != 0x0D) {
            if ((cursor & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (!IsHorizontalWhitespace(data[cursor])) return false;
            cursor++;
        }
        return true;
    }
    private static bool IsHorizontalWhitespace(byte value) => value is 0x09 or 0x20;

    private sealed class StructuredBlock {
        internal StructuredBlock(int start, int lineStart, int lineEnd, bool isExternal, bool isValid, long manifestLength, string? externalUri) {
            Start = start; LineStart = lineStart; LineEnd = lineEnd; IsExternal = isExternal; IsValid = isValid;
            ManifestLength = manifestLength; ExternalUri = externalUri;
        }
        internal int Start { get; }
        internal int LineStart { get; }
        internal int LineEnd { get; }
        internal bool IsExternal { get; }
        internal bool IsValid { get; }
        internal long ManifestLength { get; }
        internal string? ExternalUri { get; }
    }
    private sealed class TextWrapper {
        internal TextWrapper(int start, int end, bool isValid, long manifestLength) { Start = start; End = end; IsValid = isValid; ManifestLength = manifestLength; }
        internal int Start { get; }
        internal int End { get; }
        internal bool IsValid { get; }
        internal long ManifestLength { get; }
    }
    private readonly struct RemovalRange {
        internal RemovalRange(int start, int length) { Start = start; Length = length; }
        internal int Start { get; }
        internal int Length { get; }
    }
}
