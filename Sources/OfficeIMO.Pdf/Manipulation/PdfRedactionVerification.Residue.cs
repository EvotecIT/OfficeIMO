using OfficeIMO.Drawing;
using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

internal static partial class PdfRedactionVerification {
    private const int MaxDecodedRedactionVerificationStreamBytes = 16 * 1024 * 1024;

    /// <summary>Checks literal and hex string tokens in otherwise unclassified data, reusing the verifier's escape-aware readers.</summary>
    internal static bool ContainsSearchedPdfString(byte[] data, PdfRedactionSearchCriteria[] criteria, CancellationToken cancellationToken) {
        bool collect = criteria.Any(static criterion => criterion.OnEntity != null);
        bool found = false;
        for (int index = 0; index < data.Length; index++) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (data[index] == (byte)'(' && TryReadLiteralStringBytes(data, index, cancellationToken, out byte[] literal, out int literalEnd)) {
                found |= MatchesToken(PdfTextString.Decode(literal, cancellationToken));
                index = literalEnd;
            } else if (data[index] == (byte)'<' && (index + 1 >= data.Length || data[index + 1] != (byte)'<')) {
                int end = FindHexStringEnd(data, index + 1, cancellationToken);
                if (end < 0) continue;
                string decoded = PdfTextString.Decode(ReadHexStringBytes(data, index + 1, end, cancellationToken), cancellationToken);
                found |= MatchesToken(decoded);
                index = end;
            }
            if (found && !collect) return true;
        }
        return found;

        bool MatchesToken(string text) {
            bool matched = false;
            foreach (var criterion in criteria) {
                if (!criterion.Matches(text)) continue;
                if (!collect) return true;
                matched = true;
            }
            return matched;
        }
    }

    private static bool ContainsEncodedPdfMarker(byte[] pdf, string marker, bool matchCase, CancellationToken cancellationToken) {
        if (string.IsNullOrEmpty(marker)) {
            return false;
        }

        byte[][] encodings = BuildMarkerEncodings(marker, matchCase);
        for (int i = 0; i < encodings.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ContainsBytes(pdf, encodings[i], matchCase, cancellationToken) ||
                ContainsLiteralStringBytes(pdf, encodings[i], matchCase, cancellationToken) ||
                ContainsHexStringBytes(pdf, encodings[i], matchCase, cancellationToken)) {
                return true;
            }
        }

        return false;
    }

    private static bool ContainsDecodedStreamMarker(byte[] pdf, string marker, bool matchCase, PdfLoadOptions readOptions, CancellationToken cancellationToken) {
        if (string.IsNullOrEmpty(marker)) {
            return false;
        }

        Dictionary<int, PdfIndirectObject> objects;
        try {
            objects = PdfSyntax.ParseObjects(pdf, readOptions, out _, out _, cancellationToken).Map;
        } catch (OperationCanceledException) {
            throw;
        } catch (Exception ex) when (ex is not OutOfMemoryException) {
            return false;
        }

        byte[][] encodings = BuildMarkerEncodings(marker, matchCase);
        foreach (PdfIndirectObject indirect in objects.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (indirect.Value is not PdfStream stream || stream.DecodingFailed) {
                continue;
            }

            int maximumDecodedBytes = Math.Min(MaxDecodedRedactionVerificationStreamBytes, readOptions.Limits.MaxDecodedStreamBytes);
            if (!StreamDecoder.TryDecode(stream, maximumDecodedBytes, out byte[] decoded, objects)) {
                continue;
            }

            for (int i = 0; i < encodings.Length; i++) {
                if (ContainsBytes(decoded, encodings[i], matchCase, cancellationToken) ||
                    ContainsLiteralStringBytes(decoded, encodings[i], matchCase, cancellationToken) ||
                    ContainsHexStringBytes(decoded, encodings[i], matchCase, cancellationToken)) {
                    return true;
                }
            }
        }

        return false;
    }

    private static List<PdfRedactionVerificationIssue> FindUndecodableStreamIssues(byte[] pdf, PdfLoadOptions readOptions, CancellationToken cancellationToken) {
        var issues = new List<PdfRedactionVerificationIssue>();
        Dictionary<int, PdfIndirectObject> objects;
        try {
            objects = PdfSyntax.ParseObjects(pdf, readOptions, out _, out _, cancellationToken).Map;
        } catch (OperationCanceledException) {
            throw;
        } catch (Exception ex) when (ex is not OutOfMemoryException) {
            issues.Add(new PdfRedactionVerificationIssue(
                "DecodedPdfStreamInspection",
                "PDF",
                "PDF streams could not be inspected during redaction verification: " + ex.GetType().Name));
            return issues;
        }

        foreach (PdfIndirectObject indirect in objects.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (indirect.Value is not PdfStream stream) {
                continue;
            }

            if (IsOpaqueImageCodecStream(stream, objects, readOptions.Limits, cancellationToken)) {
                continue;
            }

            string objectReference = indirect.ObjectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (stream.DecodingFailed) {
                issues.Add(CreateUndecodableStreamIssue(objectReference, stream.DecodingError ?? "PDF parser reported a stream decoding failure."));
                continue;
            }

            int maximumDecodedBytes = Math.Min(MaxDecodedRedactionVerificationStreamBytes, readOptions.Limits.MaxDecodedStreamBytes);
            if (!StreamDecoder.TryDecode(stream, maximumDecodedBytes, out _, objects)) {
                issues.Add(CreateUndecodableStreamIssue(
                    objectReference,
                    "The stream filter is unsupported, uses active decode parameters, exceeds the verification size limit, or failed decoding."));
            }
        }

        return issues;
    }

    internal static bool IsOpaqueImageCodecStream(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject> objects,
        PdfReadLimits limits,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (PdfObjectLookup.ResolveChain(
                objects,
                stream.Dictionary.Items.TryGetValue("Subtype", out PdfObject? subtype) ? subtype : null) is not PdfName { Name: "Image" }) {
            return false;
        }

        if (!StreamDecoder.TryGetDeclaredFilterNames(stream.Dictionary, objects, out IReadOnlyList<string> filters) ||
            filters.Count == 0 ||
            !IsOpaqueImageCodec(filters[filters.Count - 1])) {
            return false;
        }

        if (filters.Count == 1) return true;
        for (int index = 0; index < filters.Count - 1; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!StreamDecoder.IsSupportedFilter(filters[index])) return false;
        }

        var prefixDictionary = new PdfDictionary();
        var prefixFilters = new PdfArray();
        for (int index = 0; index < filters.Count - 1; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            prefixFilters.Items.Add(new PdfName(filters[index]));
        }
        prefixDictionary.Items["Filter"] = prefixFilters;

        PdfObject? decodeParameters = stream.Dictionary.Items.TryGetValue("DecodeParms", out PdfObject? fullName)
            ? fullName
            : stream.Dictionary.Items.TryGetValue("DP", out PdfObject? abbreviatedName)
                ? abbreviatedName
                : null;
        PdfObject? resolvedDecodeParameters = PdfObjectLookup.ResolveChain(objects, decodeParameters);
        if (resolvedDecodeParameters is not null and not PdfNull) {
            if (resolvedDecodeParameters is not PdfArray decodeParametersArray ||
                decodeParametersArray.Items.Count != filters.Count) return false;
            var prefixDecodeParameters = new PdfArray();
            for (int index = 0; index < filters.Count - 1; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                prefixDecodeParameters.Items.Add(decodeParametersArray.Items[index]);
            }
            prefixDictionary.Items["DecodeParms"] = prefixDecodeParameters;
        }

        int maximumDecodedBytes = Math.Min(MaxDecodedRedactionVerificationStreamBytes, limits.MaxDecodedStreamBytes);
        if (!StreamDecoder.TryDecode(prefixDictionary, stream.Data, maximumDecodedBytes, out byte[] opaquePayload, objects)) return false;
        return filters[filters.Count - 1] is not ("DCTDecode" or "DCT") || OfficeJpegCodec.IsJpeg(opaquePayload);

        static bool IsOpaqueImageCodec(string filter) => filter is
            "DCTDecode" or "DCT" or
            "JPXDecode" or
            "CCITTFaxDecode" or "CCF" or
            "JBIG2Decode";
    }

    private static PdfRedactionVerificationIssue CreateUndecodableStreamIssue(string objectReference, string reason) {
        return new PdfRedactionVerificationIssue(
            "UndecodablePdfStream",
            objectReference,
            "PDF stream object " + objectReference + " could not be decoded during redaction verification; hidden removed content cannot be ruled out. " + reason);
    }

    private static byte[][] BuildMarkerEncodings(string marker, bool matchCase) {
        var encodings = new List<byte[]>();
        AddMarkerEncodings(encodings, marker);
        if (!matchCase) {
            AddMarkerEncodings(encodings, marker.ToUpperInvariant());
            AddMarkerEncodings(encodings, marker.ToLowerInvariant());
        }
        return encodings.ToArray();
    }

    private static void AddMarkerEncodings(List<byte[]> encodings, string marker) {
        AddEncoding(encodings, PdfEncoding.Latin1GetBytes(marker));
        AddEncoding(encodings, System.Text.Encoding.UTF8.GetBytes(marker));
        AddEncoding(encodings, System.Text.Encoding.BigEndianUnicode.GetBytes(marker));
        AddEncoding(encodings, System.Text.Encoding.Unicode.GetBytes(marker));
    }

    private static void AddEncoding(List<byte[]> encodings, byte[] candidate) {
        for (int i = 0; i < encodings.Count; i++) {
            if (BytesEqual(encodings[i], candidate)) {
                return;
            }
        }

        encodings.Add(candidate);
    }

    private static bool ContainsBytes(byte[] haystack, byte[] needle, bool matchCase, CancellationToken cancellationToken) {
        if (needle.Length == 0 || needle.Length > haystack.Length) {
            return false;
        }

        for (int i = 0; i <= haystack.Length - needle.Length; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            int j = 0;
            while (j < needle.Length && BytesEqual(haystack[i + j], needle[j], matchCase)) {
                j++;
            }

            if (j == needle.Length) {
                return true;
            }
        }

        return false;
    }

    private static bool ContainsLiteralStringBytes(byte[] pdf, byte[] markerBytes, bool matchCase, CancellationToken cancellationToken) {
        for (int i = 0; i < pdf.Length; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (pdf[i] != (byte)'(') {
                continue;
            }

            if (TryReadLiteralStringBytes(pdf, i, cancellationToken, out byte[] literalBytes, out int end)) {
                if (ContainsBytes(literalBytes, markerBytes, matchCase, cancellationToken)) {
                    return true;
                }

                i = end;
            }
        }

        return false;
    }

    private static bool TryReadLiteralStringBytes(byte[] pdf, int start, CancellationToken cancellationToken, out byte[] literalBytes, out int end) {
        var bytes = new List<byte>();
        int depth = 1;
        for (int i = start + 1; i < pdf.Length; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            byte value = pdf[i];
            if (value == (byte)'\\') {
                if (i + 1 >= pdf.Length) {
                    break;
                }

                i++;
                byte escaped = pdf[i];
                if (TryReadOctalEscape(pdf, i, out byte octalValue, out int octalEnd)) {
                    bytes.Add(octalValue);
                    i = octalEnd;
                    continue;
                }

                if (TryMapLiteralEscape(escaped, out byte mapped)) {
                    bytes.Add(mapped);
                    continue;
                }

                if (IsLineBreak(escaped)) {
                    if (escaped == (byte)'\r' && i + 1 < pdf.Length && pdf[i + 1] == (byte)'\n') {
                        i++;
                    }

                    continue;
                }

                bytes.Add(escaped);
                continue;
            }

            if (value == (byte)'(') {
                depth++;
                bytes.Add(value);
                continue;
            }

            if (value == (byte)')') {
                depth--;
                if (depth == 0) {
                    literalBytes = bytes.ToArray();
                    end = i;
                    return true;
                }

                bytes.Add(value);
                continue;
            }

            bytes.Add(value);
        }

        literalBytes = Array.Empty<byte>();
        end = start;
        return false;
    }

    private static bool TryReadOctalEscape(byte[] pdf, int firstDigit, out byte value, out int end) {
        value = 0;
        end = firstDigit;
        if (!IsOctalDigit(pdf[firstDigit])) {
            return false;
        }

        int result = 0;
        int count = 0;
        int index = firstDigit;
        while (index < pdf.Length && count < 3 && IsOctalDigit(pdf[index])) {
            result = (result * 8) + (pdf[index] - (byte)'0');
            index++;
            count++;
        }

        value = (byte)(result & 0xFF);
        end = index - 1;
        return true;
    }

    private static bool TryMapLiteralEscape(byte escaped, out byte mapped) {
        switch (escaped) {
            case (byte)'n':
                mapped = (byte)'\n';
                return true;
            case (byte)'r':
                mapped = (byte)'\r';
                return true;
            case (byte)'t':
                mapped = (byte)'\t';
                return true;
            case (byte)'b':
                mapped = 8;
                return true;
            case (byte)'f':
                mapped = 12;
                return true;
            case (byte)'(':
            case (byte)')':
            case (byte)'\\':
                mapped = escaped;
                return true;
            default:
                mapped = escaped;
                return false;
        }
    }

    private static bool ContainsHexStringBytes(byte[] pdf, byte[] markerBytes, bool matchCase, CancellationToken cancellationToken) {
        for (int i = 0; i < pdf.Length; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (pdf[i] != (byte)'<' || (i + 1 < pdf.Length && pdf[i + 1] == (byte)'<')) {
                continue;
            }

            int end = FindHexStringEnd(pdf, i + 1, cancellationToken);
            if (end < 0) {
                continue;
            }

            if (HexStringContains(pdf, i + 1, end, markerBytes, matchCase, cancellationToken)) {
                return true;
            }

            i = end;
        }

        return false;
    }

    private static int FindHexStringEnd(byte[] pdf, int start, CancellationToken cancellationToken) {
        for (int i = start; i < pdf.Length; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (pdf[i] == (byte)'>') {
                return i;
            }

            if (!IsHexDigit(pdf[i]) && !IsPdfWhiteSpace(pdf[i])) {
                return -1;
            }
        }

        return -1;
    }

    private static bool HexStringContains(byte[] pdf, int start, int end, byte[] markerBytes, bool matchCase, CancellationToken cancellationToken) {
        return ContainsBytes(ReadHexStringBytes(pdf, start, end, cancellationToken), markerBytes, matchCase, cancellationToken);
    }

    // FindHexStringEnd validates the token. Strip PDF whitespace (including NUL), not
    // Unicode whitespace, before using the strict semantic hex decoder.
    private static byte[] ReadHexStringBytes(byte[] data, int start, int end, CancellationToken cancellationToken) {
        var builder = new System.Text.StringBuilder(end - start);
        for (int i = start; i < end; i++) {
            if ((i & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (IsHexDigit(data[i])) builder.Append((char)data[i]);
        }
        return PdfTextString.DecodeHexBytes(builder.ToString(), 0, builder.Length, cancellationToken);
    }

    private static bool BytesEqual(byte[] left, byte[] right) {
        if (left.Length != right.Length) {
            return false;
        }

        for (int i = 0; i < left.Length; i++) {
            if (left[i] != right[i]) {
                return false;
            }
        }

        return true;
    }

    private static bool BytesEqual(byte left, byte right, bool matchCase) =>
        left == right || (!matchCase && ToUpperAsciiLetter(left) == ToUpperAsciiLetter(right));

    private static byte ToUpperAsciiLetter(byte value) =>
        value >= (byte)'a' && value <= (byte)'z' ? (byte)(value - 32) : value;

    private static bool IsHexDigit(byte value) {
        return (value >= (byte)'0' && value <= (byte)'9') ||
            (value >= (byte)'A' && value <= (byte)'F') ||
            (value >= (byte)'a' && value <= (byte)'f');
    }

    private static bool IsOctalDigit(byte value) {
        return value >= (byte)'0' && value <= (byte)'7';
    }

    private static bool IsLineBreak(byte value) {
        return value == (byte)'\n' || value == (byte)'\r';
    }

    private static bool IsPdfWhiteSpace(byte value) {
        return value == 0 ||
            value == 9 ||
            value == 10 ||
            value == 12 ||
            value == 13 ||
            value == 32;
    }

    private static byte ToUpperAscii(byte value) {
        if (value >= (byte)'a' && value <= (byte)'f') {
            return (byte)(value - 32);
        }

        return value;
    }
}
