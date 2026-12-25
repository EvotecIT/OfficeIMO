using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Filters;

internal static partial class StreamDecoder {
    private enum DecodeFilterKind {
        Unsupported,
        Flate,
        AsciiHex,
        Ascii85,
        RunLength,
        Lzw,
        Fax,
        Jbig2
    }

    public static byte[] Decode(
        PdfDictionary dict,
        byte[] data,
        Dictionary<int, PdfIndirectObject>? objects = null,
        int maxOutputBytes = PdfReadLimits.DefaultMaxDecodedStreamBytes,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (maxOutputBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maxOutputBytes), maxOutputBytes, "Maximum decoded stream bytes must be positive.");
        }

        if (data == null || !dict.Items.TryGetValue("Filter", out var filterObj)) {
            byte[] originalData = data ?? Array.Empty<byte>();
            ThrowIfDecodedLimitExceeded(originalData.LongLength, maxOutputBytes);
            return originalData;
        }

        if (!TryGetFilterNames(filterObj, objects, out List<string> filterNames, cancellationToken) ||
            !HasValidDecodeParmsDeclaration(dict, filterNames.Count, objects, cancellationToken) ||
            !HasValidDecodeParmsForFilters(dict, filterNames, objects, cancellationToken)) {
            return ReturnWithinDecodedLimit(data, maxOutputBytes);
        }

        byte[] original = data;
        byte[] current = data;
        for (int filterIndex = 0; filterIndex < filterNames.Count; filterIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            string filterName = filterNames[filterIndex];
            try {
                switch (GetFilterKind(filterName)) {
                    case DecodeFilterKind.Flate:
                        int flateOutputLimit = GetFilterOutputLimit(dict, filterIndex, objects, maxOutputBytes, cancellationToken);
                        if (!FlateDecoder.TryDecode(current, flateOutputLimit, out current, out bool flateLimitExceeded, cancellationToken)) {
                            if (flateLimitExceeded) {
                                throw CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
                            }

                            return ReturnWithinDecodedLimit(original, maxOutputBytes);
                        }

                        current = ApplyDecodeParms(dict, filterIndex, current, objects, maxOutputBytes, cancellationToken);
                        break;
                    case DecodeFilterKind.AsciiHex:
                        if (!AsciiHexDecoder.TryDecode(current, maxOutputBytes, out current, cancellationToken)) {
                            throw CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
                        }

                        break;
                    case DecodeFilterKind.Ascii85:
                        if (!Ascii85Decoder.TryDecode(current, maxOutputBytes, out current, cancellationToken)) {
                            throw CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
                        }

                        break;
                    case DecodeFilterKind.RunLength:
                        if (!RunLengthDecoder.TryDecode(current, maxOutputBytes, out current, cancellationToken)) {
                            throw CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
                        }

                        break;
                    case DecodeFilterKind.Fax:
                        current = DecodeFax(dict, filterIndex, current, objects, maxOutputBytes, cancellationToken);
                        break;
                    case DecodeFilterKind.Jbig2:
                        current = DecodeJbig2(dict, filterIndex, current, objects, maxOutputBytes, cancellationToken);
                        break;
                    case DecodeFilterKind.Lzw:
                        int lzwOutputLimit = GetFilterOutputLimit(dict, filterIndex, objects, maxOutputBytes, cancellationToken);
                        if (!LzwDecoder.TryDecode(current, lzwOutputLimit, out current, GetEarlyChange(dict, filterIndex, objects, cancellationToken), cancellationToken)) {
                            throw CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
                        }

                        current = ApplyDecodeParms(dict, filterIndex, current, objects, maxOutputBytes, cancellationToken);
                        break;
                    default:
                        return ReturnWithinDecodedLimit(original, maxOutputBytes);
                }
                cancellationToken.ThrowIfCancellationRequested();
                ThrowIfDecodedLimitExceeded(current.LongLength, maxOutputBytes);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf) {
                throw;
            } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
                throw;
            } catch {
                return ReturnWithinDecodedLimit(original, maxOutputBytes);
            }
        }

        return ReturnWithinDecodedLimit(current, maxOutputBytes);
    }

    internal static byte[] Decode(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject>? objects = null,
        int maxOutputBytes = PdfReadLimits.DefaultMaxDecodedStreamBytes,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (maxOutputBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maxOutputBytes), maxOutputBytes, "Maximum decoded stream bytes must be positive.");
        }

        if (TryDecodeCore(stream, maxOutputBytes, out byte[] decoded, out OfficeLimitExceededException? limitException, objects, cancellationToken)) {
            return decoded;
        }
        if (limitException is not null) throw limitException;
        ThrowIfDecodedLimitExceeded(stream.DataLongLength, maxOutputBytes);
        return stream.GetData(cancellationToken);
    }

    public static bool TryDecode(PdfDictionary dict, byte[] data, int maxOutputBytes, out byte[] decoded, Dictionary<int, PdfIndirectObject>? objects = null) {
        return TryDecodeCore(dict, data, maxOutputBytes, out decoded, out _, objects);
    }

    internal static bool TryDecode(
        PdfStream stream,
        int maxOutputBytes,
        out byte[] decoded,
        Dictionary<int, PdfIndirectObject>? objects = null) =>
        TryDecodeCore(stream, maxOutputBytes, out decoded, out _, objects, CancellationToken.None);

    internal static bool TryDecode(
        PdfDictionary dict,
        byte[] data,
        int maxOutputBytes,
        out byte[] decoded,
        out bool decodedLimitExceeded,
        Dictionary<int, PdfIndirectObject>? objects = null) {
        bool succeeded = TryDecodeCore(dict, data, maxOutputBytes, out decoded, out OfficeLimitExceededException? limitException, objects);
        decodedLimitExceeded = limitException is not null;
        return succeeded;
    }

    internal static bool TryDecode(
        PdfStream stream,
        int maxOutputBytes,
        out byte[] decoded,
        out bool decodedLimitExceeded,
        Dictionary<int, PdfIndirectObject>? objects = null,
        CancellationToken cancellationToken = default) {
        bool succeeded = TryDecodeCore(
            stream,
            maxOutputBytes,
            out decoded,
            out OfficeLimitExceededException? limitException,
            objects,
            cancellationToken);
        decodedLimitExceeded = limitException is not null;
        return succeeded;
    }

    internal static byte[] DecodeRequired(
        PdfDictionary dict,
        byte[] data,
        Dictionary<int, PdfIndirectObject>? objects = null,
        int maxOutputBytes = PdfReadLimits.DefaultMaxDecodedStreamBytes,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (maxOutputBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maxOutputBytes), maxOutputBytes, "Maximum decoded stream bytes must be positive.");
        }

        if (TryDecodeCore(dict, data, maxOutputBytes, out byte[] decoded, out OfficeLimitExceededException? limitException, objects, cancellationToken)) {
            return decoded;
        }

        if (limitException is not null) {
            throw limitException;
        }

        throw new InvalidDataException("PDF stream could not be decoded using its declared filters.");
    }

    internal static byte[] DecodeRequired(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject>? objects = null,
        int maxOutputBytes = PdfReadLimits.DefaultMaxDecodedStreamBytes,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (maxOutputBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maxOutputBytes), maxOutputBytes, "Maximum decoded stream bytes must be positive.");
        }

        if (TryDecodeCore(stream, maxOutputBytes, out byte[] decoded, out OfficeLimitExceededException? limitException, objects, cancellationToken)) {
            return decoded;
        }

        if (limitException is not null) {
            throw limitException;
        }

        throw new InvalidDataException("PDF stream could not be decoded using its declared filters.");
    }

    internal static int ValidateRequired(
        PdfStream stream,
        Dictionary<int, PdfIndirectObject>? objects = null,
        int maxOutputBytes = PdfReadLimits.DefaultMaxDecodedStreamBytes,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (maxOutputBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maxOutputBytes), maxOutputBytes, "Maximum decoded stream bytes must be positive.");
        }

        if (!stream.Dictionary.Items.TryGetValue("Filter", out PdfObject? filterObject) ||
            ResolveObject(filterObject, objects, cancellationToken) is PdfNull) {
            if (stream.DataLongLength > maxOutputBytes) {
                throw CreateDecodedLimitException(maxOutputBytes, stream.DataLongLength);
            }
            return stream.DataLength;
        }

        PdfObject? resolvedFilter = ResolveObject(filterObject, objects, cancellationToken);
        if (resolvedFilter is PdfName filterName &&
            GetFilterKind(filterName.Name) == DecodeFilterKind.Flate &&
            HasNoEffectiveDecodeParms(stream.Dictionary, objects, cancellationToken)) {
            stream.GetDataSegment(out byte[] data, out int offset, out int length, cancellationToken);
            if (FlateDecoder.TryValidate(
                    data,
                    offset,
                    length,
                    maxOutputBytes,
                    out int decodedLength,
                    out bool limitExceeded,
                    cancellationToken)) {
                return decodedLength;
            }
            if (limitExceeded) {
                throw CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
            }
            throw new InvalidDataException("PDF stream could not be decoded using its declared filters.");
        }

        return DecodeRequired(stream, objects, maxOutputBytes, cancellationToken).Length;
    }

    private static bool HasNoEffectiveDecodeParms(
        PdfDictionary dictionary,
        Dictionary<int, PdfIndirectObject>? objects,
        CancellationToken cancellationToken) =>
        !dictionary.Items.TryGetValue("DecodeParms", out PdfObject? decodeParms) ||
        ResolveObject(decodeParms, objects, cancellationToken) is PdfNull;

    private static bool TryDecodeCore(
        PdfDictionary dict,
        byte[] data,
        int maxOutputBytes,
        out byte[] decoded,
        out OfficeLimitExceededException? limitException,
        Dictionary<int, PdfIndirectObject>? objects,
        CancellationToken cancellationToken = default) =>
        TryDecodeCore(dict, data, 0, data?.Length ?? 0, maxOutputBytes, out decoded, out limitException, objects, cancellationToken);

    private static bool TryDecodeCore(
        PdfStream stream,
        int maxOutputBytes,
        out byte[] decoded,
        out OfficeLimitExceededException? limitException,
        Dictionary<int, PdfIndirectObject>? objects,
        CancellationToken cancellationToken, int stopBeforeFilter = int.MaxValue,
        Func<int, byte[]?, byte[], int, int, bool>? beforeFilter = null) {
        stream.GetDataSegment(out byte[] data, out int offset, out int length, cancellationToken);
        return TryDecodeCore(stream.Dictionary, data, offset, length, maxOutputBytes, out decoded, out limitException, objects, cancellationToken, stopBeforeFilter, beforeFilter);
    }

    private static bool TryDecodeCore(
        PdfDictionary dict,
        byte[] data,
        int dataOffset,
        int dataLength,
        int maxOutputBytes,
        out byte[] decoded,
        out OfficeLimitExceededException? limitException,
        Dictionary<int, PdfIndirectObject>? objects,
        CancellationToken cancellationToken, int stopBeforeFilter = int.MaxValue,
        Func<int, byte[]?, byte[], int, int, bool>? beforeFilter = null) {
        cancellationToken.ThrowIfCancellationRequested();
        decoded = Array.Empty<byte>();
        limitException = null;
        if (maxOutputBytes < 0) {
            return false;
        }

        if (data == null || !dict.Items.TryGetValue("Filter", out var filterObj)) {
            byte[] original = GetExactData(data, dataOffset, dataLength, cancellationToken);
            if (!TryUseOriginal(original, maxOutputBytes, out decoded)) {
                limitException = CreateDecodedLimitException(maxOutputBytes, original.LongLength);
                return false;
            }

            return true;
        }

        if (!TryGetFilterNames(filterObj, objects, out List<string> filterNames, cancellationToken) ||
            !HasValidDecodeParmsDeclaration(dict, filterNames.Count, objects, cancellationToken) ||
            !HasValidDecodeParmsForFilters(dict, filterNames, objects, cancellationToken)) {
            return false;
        }

        if (filterNames.Count == 0) {
            byte[] original = GetExactData(data, dataOffset, dataLength, cancellationToken);
            if (!TryUseOriginal(original, maxOutputBytes, out decoded)) {
                limitException = CreateDecodedLimitException(maxOutputBytes, original.LongLength);
                return false;
            }

            return true;
        }

        byte[]? current = null;
        for (int filterIndex = 0; filterIndex < filterNames.Count && filterIndex < stopBeforeFilter; filterIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (beforeFilter != null) {
                if (!beforeFilter(filterIndex, current, data, dataOffset, dataLength)) {
                    decoded = current ?? Array.Empty<byte>();
                    return true;
                }
            }
            string filterName = filterNames[filterIndex];
            try {
                switch (GetFilterKind(filterName)) {
                    case DecodeFilterKind.Flate:
                        int flateOutputLimit = GetFilterOutputLimit(dict, filterIndex, objects, maxOutputBytes, cancellationToken);
                        bool flateDecoded = current is null
                            ? FlateDecoder.TryDecode(data, dataOffset, dataLength, flateOutputLimit, out current, out bool flateLimitExceeded, cancellationToken)
                            : FlateDecoder.TryDecode(current, flateOutputLimit, out current, out flateLimitExceeded, cancellationToken);
                        if (!flateDecoded) {
                            if (flateLimitExceeded) {
                                limitException = CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
                            }

                            return false;
                        }

                        current = ApplyDecodeParms(dict, filterIndex, current, objects, maxOutputBytes, cancellationToken);
                        break;
                    case DecodeFilterKind.AsciiHex:
                        current ??= GetExactData(data, dataOffset, dataLength, cancellationToken);
                        if (!AsciiHexDecoder.TryDecode(current, maxOutputBytes, out current, cancellationToken)) {
                            limitException = CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
                            return false;
                        }

                        break;
                    case DecodeFilterKind.Ascii85:
                        current ??= GetExactData(data, dataOffset, dataLength, cancellationToken);
                        if (!Ascii85Decoder.TryDecode(current, maxOutputBytes, out current, cancellationToken)) {
                            limitException = CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
                            return false;
                        }

                        break;
                    case DecodeFilterKind.RunLength:
                        current ??= GetExactData(data, dataOffset, dataLength, cancellationToken);
                        if (!RunLengthDecoder.TryDecode(current, maxOutputBytes, out current, cancellationToken)) {
                            limitException = CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
                            return false;
                        }

                        break;
                    case DecodeFilterKind.Fax:
                        current ??= GetExactData(data, dataOffset, dataLength, cancellationToken);
                        current = DecodeFax(dict, filterIndex, current, objects, maxOutputBytes, cancellationToken);
                        break;
                    case DecodeFilterKind.Jbig2:
                        current ??= GetExactData(data, dataOffset, dataLength, cancellationToken);
                        current = DecodeJbig2(dict, filterIndex, current, objects, maxOutputBytes, cancellationToken);
                        break;
                    case DecodeFilterKind.Lzw:
                        current ??= GetExactData(data, dataOffset, dataLength, cancellationToken);
                        int lzwOutputLimit = GetFilterOutputLimit(dict, filterIndex, objects, maxOutputBytes, cancellationToken);
                        if (!LzwDecoder.TryDecode(current, lzwOutputLimit, out current, GetEarlyChange(dict, filterIndex, objects, cancellationToken), cancellationToken)) {
                            limitException = CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
                            return false;
                        }

                        current = ApplyDecodeParms(dict, filterIndex, current, objects, maxOutputBytes, cancellationToken);

                        break;
                    default:
                        return false;
                }
            } catch (OfficeLimitExceededException ex) when (ex.Owner == OfficeLimitOwners.Pdf) {
                limitException = ex;
                return false;
            } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
                throw;
            } catch {
                return false;
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (current!.LongLength > maxOutputBytes) {
                limitException = CreateDecodedLimitException(maxOutputBytes, current.LongLength);
                return false;
            }
        }

        decoded = current ?? GetExactData(data, dataOffset, dataLength, cancellationToken);
        return true;
    }

    private static byte[] GetExactData(byte[]? data, int offset, int length, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (data is null || length == 0) return Array.Empty<byte>();
        if (offset == 0 && length == data.Length) return data;
        var exact = new byte[length];
        for (int copied = 0; copied < length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(64 * 1024, length - copied);
            Buffer.BlockCopy(data, offset + copied, exact, copied, count);
            copied += count;
        }
        return exact;
    }

    internal static List<string> GetUnsupportedFilters(PdfDictionary dict, Dictionary<int, PdfIndirectObject>? objects = null) =>
        GetUnsupportedFiltersCancellable(dict, objects, CancellationToken.None);

    internal static List<string> GetUnsupportedFiltersCancellable(
        PdfDictionary dict,
        Dictionary<int, PdfIndirectObject>? objects,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!dict.Items.TryGetValue("Filter", out var filterObj)) {
            return new List<string>(0);
        }

        if (!TryGetFilterNames(filterObj, objects, out List<string> filterNames, cancellationToken)) {
            return new List<string> { "MalformedFilterDeclaration" };
        }

        var unsupported = new List<string>();
        foreach (string filterName in filterNames) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!IsSupportedFilter(filterName) && !ContainsFilter(unsupported, filterName, cancellationToken)) {
                unsupported.Add(filterName);
            }
        }

        return unsupported;
    }

    internal static bool TryGetDeclaredFilterNames(
        PdfDictionary dictionary,
        Dictionary<int, PdfIndirectObject>? objects,
        out IReadOnlyList<string> filterNames) {
        if (!dictionary.Items.TryGetValue("Filter", out PdfObject? filterObject)) {
            filterNames = Array.Empty<string>();
            return true;
        }

        if (!TryGetFilterNames(filterObject, objects, out List<string> resolvedFilterNames)) {
            filterNames = Array.Empty<string>();
            return false;
        }

        filterNames = resolvedFilterNames.AsReadOnly();
        return true;
    }

    internal static bool HasDeclaredFilter(
        PdfDictionary dictionary,
        string filterName,
        Dictionary<int, PdfIndirectObject>? objects = null) {
        if (!dictionary.Items.TryGetValue("Filter", out PdfObject? filterObject)) {
            return false;
        }

        PdfObject? resolved = filterObject is PdfReference && objects is not null
            ? PdfObjectLookup.ResolveChain(objects, filterObject)
            : filterObject;
        if (resolved is PdfName declaredName) {
            return string.Equals(declaredName.Name, filterName, StringComparison.Ordinal);
        }
        if (resolved is not PdfArray filterArray) {
            return false;
        }

        for (int i = 0; i < filterArray.Items.Count; i++) {
            PdfObject item = filterArray.Items[i];
            PdfObject? resolvedItem = item is PdfReference && objects is not null
                ? PdfObjectLookup.ResolveChain(objects, item)
                : item;
            if (resolvedItem is PdfName arrayName &&
                string.Equals(arrayName.Name, filterName, StringComparison.Ordinal)) {
                return true;
            }
        }

        return false;
    }

    internal static bool HasNoEffectiveFilters(
        PdfDictionary dictionary,
        Dictionary<int, PdfIndirectObject>? objects = null) {
        if (!dictionary.Items.TryGetValue("Filter", out PdfObject? filterObject)) return true;
        return TryGetFilterNames(filterObject, objects, out List<string> filterNames) &&
            filterNames.Count == 0 &&
            HasValidDecodeParmsDeclaration(dictionary, filterCount: 0, objects);
    }

    internal static bool CanRecoverPageContentDecodeFailure(PdfDictionary dictionary,
        Dictionary<int, PdfIndirectObject> objects) =>
        TryGetDeclaredFilterNames(dictionary, objects, out IReadOnlyList<string> filters) &&
        filters.Count > 0 && filters.All(static name => GetFilterKind(name) is
            DecodeFilterKind.Flate or DecodeFilterKind.AsciiHex or DecodeFilterKind.Ascii85 or
            DecodeFilterKind.RunLength or DecodeFilterKind.Lzw);

    // A page content stream with a CCITTFax or JBIG2 filter is not skipped: those decoders report exhausted resources
    // as damaged data. Any other declared filter, including DCT, JPX (which this decoder does not support) and an
    // unknown or malformed declaration, cannot hold page content that decodes, so plain text extraction may leave the
    // stream out.
    internal static bool CanSkipUndecodablePageContent(PdfDictionary dictionary,
        Dictionary<int, PdfIndirectObject> objects) =>
        !TryGetDeclaredFilterNames(dictionary, objects, out IReadOnlyList<string> filters) ||
        !filters.Any(static name => GetFilterKind(name) is DecodeFilterKind.Fax or DecodeFilterKind.Jbig2);

    internal static bool IsSupportedFilter(string filterName) {
        return GetFilterKind(filterName) != DecodeFilterKind.Unsupported;
    }

    private static DecodeFilterKind GetFilterKind(string filterName) {
        switch (filterName) {
            case "FlateDecode":
            case "Fl":
                return DecodeFilterKind.Flate;
            case "ASCIIHexDecode":
            case "AHx":
                return DecodeFilterKind.AsciiHex;
            case "ASCII85Decode":
            case "A85":
                return DecodeFilterKind.Ascii85;
            case "RunLengthDecode":
            case "RL":
                return DecodeFilterKind.RunLength;
            case "LZWDecode":
            case "LZW":
                return DecodeFilterKind.Lzw;
            case "CCITTFaxDecode":
            case "CCF":
                return DecodeFilterKind.Fax;
            case "JBIG2Decode":
                return DecodeFilterKind.Jbig2;
            default:
                return DecodeFilterKind.Unsupported;
        }
    }

    private static bool ContainsFilter(List<string> filters, string filterName, CancellationToken cancellationToken) {
        for (int i = 0; i < filters.Count; i++) {
            if (PdfStringComparison.CompareOrdinal(filters[i], filterName, cancellationToken) == 0) {
                return true;
            }
        }

        return false;
    }

    private static bool TryUseOriginal(byte[] data, int maxOutputBytes, out byte[] decoded) {
        if (!IsWithinLimit(data, maxOutputBytes)) {
            decoded = Array.Empty<byte>();
            return false;
        }

        decoded = data;
        return true;
    }

    private static bool IsWithinLimit(byte[] data, int maxOutputBytes) {
        return data.LongLength <= maxOutputBytes;
    }

    private static void ThrowIfDecodedLimitExceeded(long actual, int maximum) {
        if (actual > maximum) {
            throw CreateDecodedLimitException(maximum, actual);
        }
    }

    private static OfficeLimitExceededException CreateDecodedLimitException(int maximum, long actual) =>
        PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxDecodedStreamBytes), maximum, actual);

    private static byte[] ReturnWithinDecodedLimit(byte[] data, int maximum) {
        ThrowIfDecodedLimitExceeded(data.LongLength, maximum);
        return data;
    }

    private static byte[] ApplyDecodeParms(
        PdfDictionary dict,
        int filterIndex,
        byte[] data,
        Dictionary<int, PdfIndirectObject>? objects,
        int maxOutputBytes,
        CancellationToken cancellationToken) {
        var decodeParms = GetDecodeParms(dict, filterIndex, objects, cancellationToken);
        if (decodeParms is null) {
            return data;
        }

        int predictor = ReadIntegerParameter(decodeParms, "Predictor", 1, objects, cancellationToken);
        if (predictor == 1) {
            return data;
        }

        if (predictor != 2 && (predictor < 10 || predictor > 15)) {
            throw new FormatException($"Unsupported PDF predictor value '{predictor}'.");
        }

        int columns = ReadPositiveIntegerParameter(decodeParms, "Columns", 1, objects, cancellationToken);
        int colors = ReadPositiveIntegerParameter(decodeParms, "Colors", 1, objects, cancellationToken);
        int bitsPerComponent = ReadIntegerParameter(decodeParms, "BitsPerComponent", 8, objects, cancellationToken);
        if (bitsPerComponent != 1 && bitsPerComponent != 2 && bitsPerComponent != 4 && bitsPerComponent != 8 && bitsPerComponent != 16) {
            throw new FormatException($"Unsupported PDF predictor bit depth '{bitsPerComponent}'.");
        }

        if (predictor == 2) {
            return TiffPredictorDecoder.Decode(data, columns, colors, bitsPerComponent, maxOutputBytes, cancellationToken);
        }

        return PngPredictorDecoder.Decode(data, columns, colors, bitsPerComponent, maxOutputBytes, cancellationToken);
    }

    private static int GetFilterOutputLimit(
        PdfDictionary dict,
        int filterIndex,
        Dictionary<int, PdfIndirectObject>? objects,
        int maxOutputBytes,
        CancellationToken cancellationToken) {
        PdfDictionary? decodeParms = GetDecodeParms(dict, filterIndex, objects, cancellationToken);
        if (decodeParms is null) {
            return maxOutputBytes;
        }

        int predictor = ReadIntegerParameter(decodeParms, "Predictor", 1, objects, cancellationToken);
        if (predictor < 10 || predictor > 15) {
            return maxOutputBytes;
        }

        int columns = ReadPositiveIntegerParameter(decodeParms, "Columns", 1, objects, cancellationToken);
        int colors = ReadPositiveIntegerParameter(decodeParms, "Colors", 1, objects, cancellationToken);
        int bitsPerComponent = ReadIntegerParameter(decodeParms, "BitsPerComponent", 8, objects, cancellationToken);
        long rowBits = checked((long)columns * colors * bitsPerComponent);
        long rowBytes = (rowBits + 7L) / 8L;
        if (rowBytes <= 0L) {
            return maxOutputBytes;
        }

        long rowCount = maxOutputBytes / rowBytes;
        long predictorInputLimit = checked(rowCount * (rowBytes + 1L));
        return predictorInputLimit >= int.MaxValue ? int.MaxValue : (int)predictorInputLimit;
    }

    private static int GetEarlyChange(PdfDictionary dict, int filterIndex, Dictionary<int, PdfIndirectObject>? objects, CancellationToken cancellationToken) {
        var decodeParms = GetDecodeParms(dict, filterIndex, objects, cancellationToken);
        if (decodeParms is null) {
            return 1;
        }

        int earlyChange = ReadIntegerParameter(decodeParms, "EarlyChange", 1, objects, cancellationToken);
        if (earlyChange != 0 && earlyChange != 1) {
            throw new FormatException($"Unsupported LZW EarlyChange value '{earlyChange}'.");
        }

        return earlyChange;
    }

    private static PdfDictionary? GetDecodeParms(PdfDictionary dict, int filterIndex, Dictionary<int, PdfIndirectObject>? objects, CancellationToken cancellationToken = default) {
        if (!dict.Items.TryGetValue("DecodeParms", out var decodeParmsObj)) {
            return null;
        }

        PdfObject? resolvedDecodeParms = ResolveObject(decodeParmsObj, objects, cancellationToken);

        if (resolvedDecodeParms is PdfDictionary directDict) {
            return filterIndex == 0 ? directDict : null;
        }

        if (resolvedDecodeParms is PdfArray decodeParmsArray &&
            filterIndex >= 0 &&
            filterIndex < decodeParmsArray.Items.Count &&
            ResolveDictionary(decodeParmsArray.Items[filterIndex], objects, cancellationToken) is PdfDictionary indexedDict) {
            return indexedDict;
        }

        return null;
    }

    private static PdfDictionary? ResolveDictionary(PdfObject? obj, Dictionary<int, PdfIndirectObject>? objects, CancellationToken cancellationToken = default) {
        if (ResolveObject(obj, objects, cancellationToken) is PdfDictionary directDictionary) {
            return directDictionary;
        }

        return null;
    }

    private static PdfObject? ResolveObject(PdfObject? obj, Dictionary<int, PdfIndirectObject>? objects, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return objects is null ? obj : PdfObjectLookup.ResolveChainCancellable(objects, obj, cancellationToken);
    }

    private static bool HasValidDecodeParmsDeclaration(
        PdfDictionary dict,
        int filterCount,
        Dictionary<int, PdfIndirectObject>? objects,
        CancellationToken cancellationToken = default) {
        if (filterCount == 0) {
            return true;
        }

        if (!dict.Items.TryGetValue("DecodeParms", out PdfObject? decodeParmsObject)) {
            return true;
        }

        PdfObject? resolved = ResolveObject(decodeParmsObject, objects, cancellationToken);
        if (resolved is PdfNull) {
            return true;
        }
        if (resolved is PdfDictionary) {
            return filterCount == 1;
        }

        if (resolved is not PdfArray decodeParmsArray || decodeParmsArray.Items.Count != filterCount) {
            return false;
        }

        foreach (PdfObject item in decodeParmsArray.Items) {
            PdfObject? entry = ResolveObject(item, objects, cancellationToken);
            if (entry is not PdfNull && entry is not PdfDictionary) {
                return false;
            }
        }

        return true;
    }

    private static bool HasValidDecodeParmsForFilters(
        PdfDictionary dict,
        List<string> filterNames,
        Dictionary<int, PdfIndirectObject>? objects,
        CancellationToken cancellationToken = default) {
        try {
            for (int filterIndex = 0; filterIndex < filterNames.Count; filterIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                PdfDictionary? decodeParms = GetDecodeParms(dict, filterIndex, objects, cancellationToken);
                if (decodeParms is null) {
                    continue;
                }

                DecodeFilterKind filterKind = GetFilterKind(filterNames[filterIndex]);
                if (filterKind == DecodeFilterKind.Fax) {
                    ValidateFaxParameters(decodeParms, objects, cancellationToken);
                    continue;
                }
                if (filterKind == DecodeFilterKind.Jbig2) {
                    // JBIG2Globals is the filter's only parameter; it must name a stream when present.
                    if (decodeParms.Items.TryGetValue("JBIG2Globals", out PdfObject? globals) &&
                        ResolveObject(globals, objects, cancellationToken) is not (PdfStream or PdfNull)) return false;
                    continue;
                }
                if (filterKind != DecodeFilterKind.Flate && filterKind != DecodeFilterKind.Lzw) {
                    if (HasResolvedNonNullEntry(decodeParms, objects, cancellationToken)) {
                        return false;
                    }

                    continue;
                }

                int predictor = ReadIntegerParameter(decodeParms, "Predictor", 1, objects, cancellationToken);
                if (predictor != 1 && predictor != 2 && (predictor < 10 || predictor > 15)) {
                    return false;
                }

                _ = ReadPositiveIntegerParameter(decodeParms, "Columns", 1, objects, cancellationToken);
                _ = ReadPositiveIntegerParameter(decodeParms, "Colors", 1, objects, cancellationToken);
                int bitsPerComponent = ReadIntegerParameter(decodeParms, "BitsPerComponent", 8, objects, cancellationToken);
                if (bitsPerComponent != 1 && bitsPerComponent != 2 && bitsPerComponent != 4 && bitsPerComponent != 8 && bitsPerComponent != 16) {
                    return false;
                }

                if (filterKind == DecodeFilterKind.Flate) {
                    if (HasResolvedNonNullParameter(decodeParms, "EarlyChange", objects, cancellationToken)) {
                        return false;
                    }

                    continue;
                }

                int earlyChange = ReadIntegerParameter(decodeParms, "EarlyChange", 1, objects, cancellationToken);
                if (earlyChange != 0 && earlyChange != 1) {
                    return false;
                }
            }

            return true;
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            throw;
        } catch {
            return false;
        }
    }

    private static bool HasResolvedNonNullEntry(
        PdfDictionary dictionary,
        Dictionary<int, PdfIndirectObject>? objects,
        CancellationToken cancellationToken = default) {
        foreach (PdfObject value in dictionary.Items.Values) {
            if (ResolveObject(value, objects, cancellationToken) is not PdfNull) {
                return true;
            }
        }

        return false;
    }

    private static bool HasResolvedNonNullParameter(
        PdfDictionary dictionary,
        string name,
        Dictionary<int, PdfIndirectObject>? objects,
        CancellationToken cancellationToken = default) {
        return dictionary.Items.TryGetValue(name, out PdfObject? value) &&
            ResolveObject(value, objects, cancellationToken) is not PdfNull;
    }

    private static bool TryGetFilterNames(
        PdfObject filterObject,
        Dictionary<int, PdfIndirectObject>? objects,
        out List<string> filterNames,
        CancellationToken cancellationToken = default) {
        filterNames = new List<string>();
        PdfObject? resolved = ResolveObject(filterObject, objects, cancellationToken);
        if (resolved is PdfNull) {
            return true;
        }

        if (resolved is PdfName filterName) {
            filterNames.Add(filterName.Name);
            return true;
        }

        if (resolved is not PdfArray filterArray) {
            return false;
        }

        foreach (PdfObject item in filterArray.Items) {
            if (ResolveObject(item, objects, cancellationToken) is not PdfName arrayFilterName) {
                filterNames.Clear();
                return false;
            }

            filterNames.Add(arrayFilterName.Name);
        }

        return true;
    }

    private static int ReadPositiveIntegerParameter(
        PdfDictionary dictionary,
        string name,
        int defaultValue,
        Dictionary<int, PdfIndirectObject>? objects,
        CancellationToken cancellationToken = default) {
        int value = ReadIntegerParameter(dictionary, name, defaultValue, objects, cancellationToken);
        if (value <= 0) {
            throw new FormatException($"PDF decode parameter '{name}' must be positive.");
        }

        return value;
    }

    private static int ReadIntegerParameter(
        PdfDictionary dictionary,
        string name,
        int defaultValue,
        Dictionary<int, PdfIndirectObject>? objects,
        CancellationToken cancellationToken = default) {
        if (!dictionary.Items.TryGetValue(name, out PdfObject? parameter)) {
            return defaultValue;
        }

        PdfObject? resolvedParameter = ResolveObject(parameter, objects, cancellationToken);
        if (resolvedParameter is PdfNull) {
            return defaultValue;
        }

        if (resolvedParameter is not PdfNumber number ||
            double.IsNaN(number.Value) ||
            double.IsInfinity(number.Value) ||
            number.Value != Math.Truncate(number.Value) ||
            number.Value < int.MinValue ||
            number.Value > int.MaxValue) {
            throw new FormatException($"PDF decode parameter '{name}' must be an integer.");
        }

        return (int)number.Value;
    }
}
