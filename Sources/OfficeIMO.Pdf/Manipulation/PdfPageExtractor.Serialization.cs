using System.Globalization;

namespace OfficeIMO.Pdf;

internal static partial class PdfPageExtractor {
    internal static PdfDictionary BuildPageDictionaryForSizeCheck(PdfDictionary dictionary, int sourceId, SerializationContext context) {
        context.CancellationToken.ThrowIfCancellationRequested();
        var result = new PdfDictionary();
        context.PageOverrides.TryGetValue(sourceId, out var pageOverrides);
        foreach (var entry in dictionary.Items) {
            context.CancellationToken.ThrowIfCancellationRequested();
            if (string.Equals(entry.Key, "Parent", StringComparison.Ordinal) ||
                pageOverrides is not null && pageOverrides.ContainsKey(entry.Key)) {
                continue;
            }
            result.Items[entry.Key] = entry.Value;
        }

        if (!result.Items.ContainsKey("Type")) result.Items["Type"] = new PdfName("Page");
        if (context.MaterializedPageValues.TryGetValue(sourceId, out var inherited)) {
            foreach (var entry in inherited) {
                context.CancellationToken.ThrowIfCancellationRequested();
                if (pageOverrides is not null && pageOverrides.ContainsKey(entry.Key)) continue;
                if (!result.Items.ContainsKey(entry.Key)) result.Items[entry.Key] = entry.Value;
            }
        }
        if (pageOverrides is not null) {
            foreach (var entry in pageOverrides) {
                context.CancellationToken.ThrowIfCancellationRequested();
                result.Items[entry.Key] = entry.Value;
            }
        }
        return result;
    }

    /// <summary>Serializes a copied page directly into its final indirect-object bytes.</summary>
    internal static PdfSerializedObject SerializeIndirectPageDictionary(int objectNumber, PdfDictionary dictionary, int sourceId, SerializationContext context) {
        context.CancellationToken.ThrowIfCancellationRequested();
        StringBuilder sb = StartIndirectObject(objectNumber);
        AppendPageDictionary(sb, dictionary, sourceId, context);
        return FinishIndirectObject(sb, context);
    }

    private static void AppendPageDictionary(StringBuilder sb, PdfDictionary dictionary, int sourceId, SerializationContext context) {
        sb.Append("<< ");
    
        bool hasType = false;
        context.PageOverrides.TryGetValue(sourceId, out var pageOverrides);
        foreach (var entry in dictionary.Items) {
            context.CancellationToken.ThrowIfCancellationRequested();
            if (string.Equals(entry.Key, "Parent", StringComparison.Ordinal)) {
                continue;
            }
    
            if (pageOverrides is not null && pageOverrides.ContainsKey(entry.Key)) {
                continue;
            }
    
            if (string.Equals(entry.Key, "Type", StringComparison.Ordinal)) {
                hasType = true;
            }
    
            AppendDictionaryEntry(sb, entry.Key, entry.Value, context);
        }
    
        if (!hasType) {
            sb.Append("/Type /Page ");
        }
    
        sb.Append("/Parent ");
        PdfSyntaxEscaper.AppendIndirectReference(sb, context.PagesObjectId);
        sb.Append(' ');
    
        if (context.MaterializedPageValues.TryGetValue(sourceId, out var inherited)) {
            foreach (var entry in inherited) {
                context.CancellationToken.ThrowIfCancellationRequested();
                if (pageOverrides is not null && pageOverrides.ContainsKey(entry.Key)) {
                    continue;
                }
    
                if (!dictionary.Items.ContainsKey(entry.Key)) {
                    AppendDictionaryEntry(sb, entry.Key, entry.Value, context);
                }
            }
        }
    
        if (pageOverrides is not null) {
            foreach (var entry in pageOverrides) {
                context.CancellationToken.ThrowIfCancellationRequested();
                AppendDictionaryEntry(sb, entry.Key, entry.Value, context);
            }
        }
    
        sb.Append(">>\n");
    }

    // The serialized body always ends with an EOL, so the final bytes match WrapIndirectObjectCancellable.
    private static StringBuilder StartIndirectObject(int objectNumber) {
        if (objectNumber < 1) throw new ArgumentOutOfRangeException(nameof(objectNumber), "PDF object number must be positive.");
        return TakeObjectBuilder().Append(objectNumber.ToString(CultureInfo.InvariantCulture)).Append(" 0 obj\n");
    }

    // A rewrite serializes every object through a builder, so one per thread is reused instead of growing a new one per object.
    [ThreadStatic]
    private static StringBuilder? t_objectBuilder;
    private const int MaximumRetainedObjectBuilderCapacity = 16 * 1024;

    private static StringBuilder TakeObjectBuilder() {
        StringBuilder builder = t_objectBuilder ?? new StringBuilder(256);
        t_objectBuilder = null;
        return builder.Clear();
    }

    private static void ReleaseObjectBuilder(StringBuilder builder) {
        if (builder.Capacity <= MaximumRetainedObjectBuilderCapacity) t_objectBuilder = builder;
    }

    private static PdfSerializedObject FinishIndirectObject(StringBuilder sb, SerializationContext context) {
        sb.Append("endobj\n");
        byte[] bytes = PdfEncoding.Latin1GetBytesCancellable(sb, context.CancellationToken);
        ReleaseObjectBuilder(sb);
        return PdfSerializedObject.FromBytes(bytes);
    }
    
    internal static byte[] SerializeObject(PdfObject value, SerializationContext context) {
        context.CancellationToken.ThrowIfCancellationRequested();
        if (value is PdfStream stream) {
            return SerializeStream(stream, context);
        }
    
        StringBuilder sb = TakeObjectBuilder();
        AppendObject(sb, value, context);
        sb.Append('\n');
        byte[] bytes = PdfEncoding.Latin1GetBytesCancellable(sb, context.CancellationToken);
        ReleaseObjectBuilder(sb);
        return bytes;
    }

    /// <summary>Serializes an indirect object without buffering a stream body a second time.</summary>
    internal static byte[] SerializeIndirectObject(int objectNumber, PdfObject value, SerializationContext context) =>
        value is PdfStream stream
            ? PdfObjectBytes.WrapStreamObject(objectNumber, BuildStreamDictionary(stream, context), stream, context.CancellationToken)
            : PdfObjectBytes.WrapIndirectObjectCancellable(objectNumber, SerializeObject(value, context), context.CancellationToken);

    /// <summary>Serializes an indirect object for final assembly without copying a retained stream payload.</summary>
    internal static PdfSerializedObject SerializeIndirectObjectForAssembly(
        int objectNumber,
        PdfObject value,
        SerializationContext context) =>
        value is PdfStream stream
            ? PdfObjectBytes.SegmentStreamObject(objectNumber, BuildStreamDictionary(stream, context), stream, context.CancellationToken)
            : SerializeIndirectValue(objectNumber, value, context);

    private static PdfSerializedObject SerializeIndirectValue(int objectNumber, PdfObject value, SerializationContext context) {
        context.CancellationToken.ThrowIfCancellationRequested();
        StringBuilder sb = StartIndirectObject(objectNumber);
        AppendObject(sb, value, context);
        sb.Append('\n');
        return FinishIndirectObject(sb, context);
    }

    internal static void EnsureSerializedObjectWithinLimit(PdfObject value, SerializationContext context, long maximumBytes) {
        if (maximumBytes < 0 || CountSerializedObjectBytes(value, context, maximumBytes) > maximumBytes) {
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The rewritten PDF exceeds the configured output limit.");
        }
    }

    internal static void EnsureSerializedIndirectObjectWithinLimit(
        PdfObject value,
        SerializationContext context,
        int objectNumber,
        long maximumBytes) {
        if (maximumBytes < 0) {
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The rewritten PDF exceeds the configured output limit.");
        }
        long total = CountSerializedObjectBytes(value, context, maximumBytes);
        total = AddCounted(total, objectNumber.ToString(CultureInfo.InvariantCulture).Length + 14L, maximumBytes);
        if (maximumBytes < 0 || total > maximumBytes) {
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The rewritten PDF exceeds the configured output limit.");
        }
    }

    /// <summary>Counts the bytes an object takes when it is written, without its number and end marker.</summary>
    internal static long CountSerializedObjectBytes(PdfObject value, SerializationContext context, long maximumBytes) {
        if (value is PdfStream stream) return CountStreamBytes(stream, context, maximumBytes);
        return AddCounted(CountValueBytes(value, context, maximumBytes), 1L, maximumBytes);
    }

    private static long CountValueBytes(PdfObject value, SerializationContext context, long maximumBytes) {
        context.CancellationToken.ThrowIfCancellationRequested();
        switch (value) {
            case PdfStream:
                throw new NotSupportedException("Direct PDF streams inside arrays or dictionaries are not supported by page extraction yet.");
            case PdfNumber number:
                return FormatNumber(number.Value).Length;
            case PdfBoolean boolean:
                return boolean.Value ? 4L : 5L;
            case PdfName name:
                return AddCounted(1L, CountNameBytes(name.Name, maximumBytes, context.CancellationToken), maximumBytes);
            case PdfStringObj text:
                return context.PreserveRawStringBytes
                    ? CountHexStringBytes(text.RawBytes.LongLength, maximumBytes)
                    : text.PreserveRawBytes || !text.UseTextStringEncoding
                        ? CountLiteralBytes(text.RawBytes, maximumBytes, context.CancellationToken)
                        : CountTextStringBytes(text.Value, maximumBytes, context.CancellationToken);
            case PdfNull:
                return 4L;
            case PdfReference reference:
                ValidateReferenceGeneration(reference, context);
                if (!context.NumberMap.TryGetValue(reference.ObjectNumber, out int newObjectNumber)) {
                    if (context.UndefinedObjectNumbers.Contains(reference.ObjectNumber)) return 4L;
                    throw new InvalidOperationException("PDF object " + reference.ObjectNumber.ToString(CultureInfo.InvariantCulture) + " was referenced but not copied.");
                }
                int generation = context.PreserveReferenceGenerations && newObjectNumber == reference.ObjectNumber
                    ? reference.Generation
                    : 0;
                return newObjectNumber.ToString(CultureInfo.InvariantCulture).Length +
                    generation.ToString(CultureInfo.InvariantCulture).Length + 3L;
            case PdfArray array:
                long arrayBytes = 2L;
                foreach (PdfObject item in array.Items) {
                    context.CancellationToken.ThrowIfCancellationRequested();
                    arrayBytes = AddCounted(arrayBytes, CountValueBytes(item, context, maximumBytes), maximumBytes);
                    arrayBytes = AddCounted(arrayBytes, 1L, maximumBytes);
                }
                return AddCounted(arrayBytes, 1L, maximumBytes);
            case PdfDictionary dictionary:
                return CountDictionaryBytes(dictionary, context, maximumBytes, excludeLength: false);
            default:
                throw new NotSupportedException("Unsupported PDF object type: " + value.GetType().Name);
        }
    }

    private static long CountStreamBytes(PdfStream stream, SerializationContext context, long maximumBytes) {
        long dictionaryBytes = 3L;
        foreach (KeyValuePair<string, PdfObject> entry in stream.Dictionary.Items) {
            context.CancellationToken.ThrowIfCancellationRequested();
            if (string.Equals(entry.Key, "Length", StringComparison.Ordinal)) continue;
            dictionaryBytes = AddCounted(dictionaryBytes, 2L, maximumBytes);
            dictionaryBytes = AddCounted(dictionaryBytes, CountNameBytes(entry.Key, maximumBytes, context.CancellationToken), maximumBytes);
            dictionaryBytes = AddCounted(dictionaryBytes, CountValueBytes(entry.Value, context, maximumBytes), maximumBytes);
            dictionaryBytes = AddCounted(dictionaryBytes, 1L, maximumBytes);
        }
        dictionaryBytes = AddCounted(dictionaryBytes, 8L, maximumBytes); // /Length plus trailing separator.
        dictionaryBytes = AddCounted(dictionaryBytes, stream.DataLength.ToString(CultureInfo.InvariantCulture).Length, maximumBytes);
        dictionaryBytes = AddCounted(dictionaryBytes, 3L, maximumBytes); //  >>
        long total = AddCounted(dictionaryBytes, 8L, maximumBytes); // \nstream\n
        total = AddCounted(total, stream.DataLongLength, maximumBytes);
        return AddCounted(total, 11L, maximumBytes); // \nendstream\n
    }

    private static long CountDictionaryBytes(PdfDictionary dictionary, SerializationContext context, long maximumBytes, bool excludeLength) {
        long total = 3L;
        foreach (KeyValuePair<string, PdfObject> entry in dictionary.Items) {
            context.CancellationToken.ThrowIfCancellationRequested();
            if (excludeLength && string.Equals(entry.Key, "Length", StringComparison.Ordinal)) continue;
            total = AddCounted(total, 2L, maximumBytes);
            total = AddCounted(total, CountNameBytes(entry.Key, maximumBytes, context.CancellationToken), maximumBytes);
            total = AddCounted(total, CountValueBytes(entry.Value, context, maximumBytes), maximumBytes);
            total = AddCounted(total, 1L, maximumBytes);
        }
        return AddCounted(total, 2L, maximumBytes);
    }

    private static long CountNameBytes(string value, long maximumBytes, CancellationToken cancellationToken) {
        long asciiBytes = 0L;
        long escapedAsciiBytes = 0L;
        foreach (char character in value) {
            cancellationToken.ThrowIfCancellationRequested();
            if (character >= 0x80) continue;
            asciiBytes++;
            if (character <= 0x20 || character == 0x7F || IsNameDelimiter(character)) escapedAsciiBytes++;
        }

        long utf8Bytes = 0L;
        for (int index = 0; index < value.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int length = Math.Min(1024, value.Length - index);
            if (index + length < value.Length && char.IsHighSurrogate(value[index + length - 1]) && char.IsLowSurrogate(value[index + length])) length++;
#if NET6_0_OR_GREATER
            utf8Bytes += Encoding.UTF8.GetByteCount(value.AsSpan(index, length));
#else
            utf8Bytes += Encoding.UTF8.GetByteCount(value.Substring(index, length));
#endif
            index += length;
        }
        long encodedNonAsciiBytes = utf8Bytes - asciiBytes;
        long total = AddCounted(asciiBytes, MultiplyCounted(escapedAsciiBytes, 2L, maximumBytes), maximumBytes);
        return AddCounted(total, MultiplyCounted(encodedNonAsciiBytes, 3L, maximumBytes), maximumBytes);
    }

    private static long CountLiteralBytes(byte[] bytes, long maximumBytes, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        long total = 2L;
        for (int index = 0; index < bytes.Length; index++) {
            if ((index & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            total = AddCounted(total, CountLiteralCharacterBytes((char)bytes[index]), maximumBytes);
        }
        return total;
    }

    private static long CountLiteralCharacterBytes(char character) =>
        character is '\\' or '(' or ')' or '\r' or '\n' or '\t' or '\b' or '\f' ? 2L
            : character < 32 || character == 127 ? 4L : 1L;

    private static long CountTextStringBytes(string value, long maximumBytes, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        long encodedBytes = PdfTextString.CanEncodeAsAscii(value, cancellationToken)
            ? value.Length
            : AddCounted(2L, MultiplyCounted(value.Length, 2L, maximumBytes), maximumBytes);
        cancellationToken.ThrowIfCancellationRequested();
        return CountHexStringBytes(encodedBytes, maximumBytes);
    }

    private static long CountHexStringBytes(long byteCount, long maximumBytes) =>
        AddCounted(MultiplyCounted(byteCount, 2L, maximumBytes), 2L, maximumBytes);

    private static bool IsNameDelimiter(char character) =>
        character is '(' or ')' or '<' or '>' or '[' or ']' or '{' or '}' or '/' or '%' or '#';

    private static long MultiplyCounted(long value, long multiplier, long maximumBytes) =>
        value > maximumBytes / multiplier ? ExceededCount(maximumBytes) : value * multiplier;

    private static long AddCounted(long current, long added, long maximumBytes) =>
        current > maximumBytes || added > maximumBytes - current ? ExceededCount(maximumBytes) : current + added;

    private static long ExceededCount(long maximumBytes) =>
        maximumBytes == long.MaxValue ? long.MaxValue : maximumBytes + 1L;
    
    private static byte[] SerializeStream(PdfStream stream, SerializationContext context) {
        string dictionary = BuildStreamDictionary(stream, context);
        return PdfObjectBytes.WrapStreamBody(dictionary, stream, context.CancellationToken);
    }
    
    private static string BuildStreamDictionary(PdfStream stream, SerializationContext context) {
        context.CancellationToken.ThrowIfCancellationRequested();
        StringBuilder sb = TakeObjectBuilder();
        sb.Append("<< ");
        foreach (var entry in stream.Dictionary.Items) {
            context.CancellationToken.ThrowIfCancellationRequested();
            if (!string.Equals(entry.Key, "Length", StringComparison.Ordinal)) {
                AppendDictionaryEntry(sb, entry.Key, entry.Value, context);
            }
        }
    
        sb.Append("/Length ")
            .Append(stream.DataLength.ToString(CultureInfo.InvariantCulture))
            .Append(" >>");
    
        string dictionary = PdfEncoding.StringBuilderToStringCancellable(sb, 0, sb.Length, context.CancellationToken);
        ReleaseObjectBuilder(sb);
        return dictionary;
    }
    
    private static byte[] SerializeStreamBody(string dictionary, byte[] data) {
        return PdfObjectBytes.WrapStreamBody(dictionary, data);
    }
    
    private static void AppendDictionaryEntry(StringBuilder sb, string key, PdfObject value, SerializationContext context) {
        context.CancellationToken.ThrowIfCancellationRequested();
        sb.Append('/');
        AppendName(sb, key, context.CancellationToken);
        sb.Append(' ');
        AppendObject(sb, value, context);
        sb.Append(' ');
    }
    
    // Nearly every name is written as it is; only one with a character to escape is copied character by character.
    private static void AppendName(StringBuilder sb, string name, CancellationToken cancellationToken) {
        for (int index = 0; index < name.Length; index++) {
            char character = name[index];
            if (character <= 0x20 || character >= 0x7F || IsNameDelimiter(character) || index >= 1024) {
                PdfSyntaxEscaper.AppendName(sb, name, cancellationToken);
                return;
            }
        }
        sb.Append(name);
    }

    private static void AppendObject(StringBuilder sb, PdfObject value, SerializationContext context) {
        context.CancellationToken.ThrowIfCancellationRequested();
        switch (value) {
            case PdfNumber number:
                AppendNumber(sb, number.Value);
                break;
            case PdfBoolean boolean:
                sb.Append(boolean.Value ? "true" : "false");
                break;
            case PdfName name:
                sb.Append('/');
                AppendName(sb, name.Name, context.CancellationToken);
                break;
            case PdfStringObj text:
                if (context.PreserveRawStringBytes) {
                    PdfSyntaxEscaper.AppendHexStringCancellable(sb, text.RawBytes, context.CancellationToken);
                } else if (text.PreserveRawBytes) {
                    PdfSyntaxEscaper.AppendLiteralBytesCancellable(sb, text.RawBytes, context.CancellationToken);
                } else if (text.UseTextStringEncoding) {
                    PdfSyntaxEscaper.AppendTextStringCancellable(sb, text.Value, context.CancellationToken);
                } else {
                    PdfSyntaxEscaper.AppendLiteralBytesCancellable(sb, text.RawBytes, context.CancellationToken);
                }
                break;
            case PdfNull:
                sb.Append("null");
                break;
            case PdfReference reference:
                ValidateReferenceGeneration(reference, context);
                if (!context.NumberMap.TryGetValue(reference.ObjectNumber, out int newObjectNumber)) {
                    if (context.UndefinedObjectNumbers.Contains(reference.ObjectNumber)) {
                        sb.Append("null");
                        break;
                    }
                    throw new InvalidOperationException("PDF object " + reference.ObjectNumber.ToString(CultureInfo.InvariantCulture) + " was referenced but not copied.");
                }

                int generation = context.PreserveReferenceGenerations && newObjectNumber == reference.ObjectNumber
                    ? reference.Generation
                    : 0;
                PdfSyntaxEscaper.AppendIndirectReference(sb, newObjectNumber, generation);
                break;
            case PdfArray array:
                sb.Append("[ ");
                foreach (var item in array.Items) {
                    context.CancellationToken.ThrowIfCancellationRequested();
                    AppendObject(sb, item, context);
                    sb.Append(' ');
                }
                sb.Append(']');
                break;
            case PdfDictionary dictionary:
                sb.Append("<< ");
                foreach (var entry in dictionary.Items) {
                    context.CancellationToken.ThrowIfCancellationRequested();
                    AppendDictionaryEntry(sb, entry.Key, entry.Value, context);
                }
                sb.Append(">>");
                break;
            case PdfStream:
                throw new NotSupportedException("Direct PDF streams inside arrays or dictionaries are not supported by page extraction yet.");
            default:
                throw new NotSupportedException("Unsupported PDF object type: " + value.GetType().Name);
        }
    }
    
    private static void ValidateReferenceGeneration(PdfReference reference, SerializationContext context) {
        if (context.SourceObjects is not null &&
            context.SourceObjects.TryGetValue(reference.ObjectNumber, out PdfIndirectObject? activeObject)) {
            if (reference.Generation != activeObject.Generation) {
                throw BuildGenerationMismatchException(reference, activeObject.Generation);
            }
    
            return;
        }
    
        if (reference.ObjectNumber < 0 && reference.Generation != 0) {
            throw new InvalidOperationException("Additional PDF object " + reference.ObjectNumber.ToString(CultureInfo.InvariantCulture) + " was referenced with generation " + reference.Generation.ToString(CultureInfo.InvariantCulture) + "; additional rewrite objects must use generation 0.");
        }
    }
    
    private static InvalidOperationException BuildGenerationMismatchException(PdfReference reference, int activeGeneration) {
        return new InvalidOperationException(
            "PDF object " +
            reference.ObjectNumber.ToString(CultureInfo.InvariantCulture) +
            " " +
            reference.Generation.ToString(CultureInfo.InvariantCulture) +
            " R was referenced, but the active object generation is " +
            activeGeneration.ToString(CultureInfo.InvariantCulture) +
            ".");
    }
    
    internal static string BuildInfoDictionary(PdfDocumentProperties metadata) {
        return PdfInfoDictionaryBuilder.Build(metadata);
    }

    internal static byte[] BuildInfoDictionaryBytesCancellable(PdfDocumentProperties metadata, CancellationToken cancellationToken) {
        return PdfInfoDictionaryBuilder.BuildBytesCancellable(metadata, cancellationToken);
    }
    
    internal static byte[] WrapObject(int objectNumber, byte[] body) {
        return PdfObjectBytes.WrapIndirectObject(objectNumber, body);
    }
    
    internal static byte[] Assemble(
        List<byte[]> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        PdfFileForm form = PdfFileForm.ClassicTable,
        CancellationToken cancellationToken = default) {
        return PdfFileAssembler.Assemble(objects, catalogId, infoId, fileVersion, form: form, cancellationToken: cancellationToken);
    }

    internal static byte[] Assemble(
        List<PdfSerializedObject> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        PdfFileForm form,
        CancellationToken cancellationToken = default) =>
        PdfFileAssembler.Assemble(objects, catalogId, infoId, fileVersion, form: form, cancellationToken: cancellationToken);

    internal static PdfFileVersion GetSourceFileVersion(byte[] pdf) {
        return PdfFileAssembler.ParseHeaderVersionOrDefault(PdfSyntax.GetHeaderVersion(pdf));
    }
    
    private static string FormatNumber(double value) => PdfNumberFormatter.Precise(value);

    private static void AppendNumber(StringBuilder destination, double value) {
#if NET6_0_OR_GREATER
        Span<char> buffer = stackalloc char[64];
        // Most imported numbers are whole. Below 1E15 their digits are the round-trip form; negative zero keeps its sign.
        if (Math.Abs(value) < 1E15D) {
            long whole = (long)value;
            if (BitConverter.DoubleToInt64Bits(whole) == BitConverter.DoubleToInt64Bits(value) &&
                whole.TryFormat(buffer, out int wholeWritten, default, CultureInfo.InvariantCulture)) {
                destination.Append(buffer.Slice(0, wholeWritten));
                return;
            }
        }
        // Keep the allocation-free common path, but preserve imported PDF reals
        // exactly and expand exponent notation through the canonical formatter.
        if (!double.IsNaN(value) && !double.IsInfinity(value) &&
            value.TryFormat(buffer, out int realWritten, "R", CultureInfo.InvariantCulture) &&
            buffer.Slice(0, realWritten).IndexOf('E') < 0 &&
            buffer.Slice(0, realWritten).IndexOf('e') < 0) {
            destination.Append(buffer.Slice(0, realWritten));
            return;
        }
#endif
        destination.Append(FormatNumber(value));
    }
    
}
