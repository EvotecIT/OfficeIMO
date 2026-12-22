using System.Globalization;

namespace OfficeIMO.Pdf;

internal enum PdfIncrementalXrefFormat {
    Automatic,
    ClassicTable,
    XrefStream
}

/// <summary>Shared serializer for append-only indirect-object revisions.</summary>
internal static class PdfIncrementalObjectWriter {
    public static byte[] Append(
        byte[] pdf,
        Dictionary<int, PdfIndirectObject> objects,
        PdfDocumentSecurityInfo security,
        string trailerRaw,
        IEnumerable<int>? changedObjectNumbers = null,
        IReadOnlyList<(int ObjectNumber, byte[] Bytes)>? rawObjects = null,
        int? infoObjectNumberOverride = null,
        PdfIncrementalXrefFormat format = PdfIncrementalXrefFormat.Automatic,
        PdfStandardSecurityHandler? encryptionHandler = null,
        long? maximumOutputBytes = null,
        PdfIncrementalUpdater.SignaturePlaceholder? signaturePlaceholder = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(objects, nameof(objects));
        Guard.NotNull(security, nameof(security));
        Guard.NotNull(trailerRaw, nameof(trailerRaw));
        cancellationToken.ThrowIfCancellationRequested();

        if (!security.RootObjectNumber.HasValue) {
            throw new InvalidOperationException("PDF root catalog reference is required for an incremental update.");
        }

        if (!security.LastStartXrefOffset.HasValue) {
            throw new InvalidOperationException("PDF startxref offset is required for an incremental update.");
        }

        if (security.HasEncryption && encryptionHandler is null) {
            throw new NotSupportedException("Appending objects in an encrypted PDF requires an authenticated encryption context.");
        }

        IReadOnlyList<(int ObjectNumber, byte[] Bytes)> effectiveRawObjects = rawObjects ?? Array.Empty<(int ObjectNumber, byte[] Bytes)>();
        if (security.HasEncryption && effectiveRawObjects.Count > 0) {
            throw new NotSupportedException("Raw incremental objects cannot be appended to an encrypted PDF. Supply typed PDF objects so strings and streams are encrypted with their object keys.");
        }

        // Only the signature builder can produce this exception to typed-object serialization.
        // Its Contents bytes are exempt from encryption; every other string uses the object key.
        if (signaturePlaceholder is not null) {
            if (!ReferenceEquals(signaturePlaceholder.EncryptionHandler, encryptionHandler) ||
                objects.ContainsKey(signaturePlaceholder.ObjectNumber) ||
                effectiveRawObjects.Any(item => item.ObjectNumber == signaturePlaceholder.ObjectNumber)) {
                throw new InvalidOperationException("The signature placeholder must be a new object using the authenticated encryption context.");
            }
            effectiveRawObjects = effectiveRawObjects.Concat(new[] {
                (signaturePlaceholder.ObjectNumber, signaturePlaceholder.Bytes)
            }).ToArray();
        }

        // A /Prev that leads to no readable section would leave the output unreadable outside recovery. The update then
        // continues an index of the source rebuilt from its objects; those inside object streams are written with the update.
        (int ObjectNumber, int Generation)[]? recoveredEntries = null;
        if (!PdfSyntax.HasIntactXrefChain(pdf, objects, cancellationToken)) {
            ILookup<bool, PdfIndirectObject> located = objects.Values.OrderBy(static item => item.ObjectNumber)
                .ToLookup(item => PdfSyntax.IsIndirectObjectAt(pdf, item.SourceOffset, item.ObjectNumber, item.Generation, cancellationToken));
            recoveredEntries = located[true].Select(static item => (item.ObjectNumber, item.Generation)).ToArray();
            changedObjectNumbers = (changedObjectNumbers ?? Array.Empty<int>()).Concat(located[false].Select(static item => item.ObjectNumber)).ToArray();
        }

        List<SerializedObject> serialized = SerializeObjects(objects, changedObjectNumbers, effectiveRawObjects, encryptionHandler, cancellationToken);
        if (serialized.Count == 0) {
            throw new ArgumentException("At least one changed or new indirect object is required for an incremental update.", nameof(changedObjectNumbers));
        }

        PdfIncrementalXrefFormat effectiveFormat = format == PdfIncrementalXrefFormat.Automatic
            ? GetLastXrefFormat(pdf, security)
            : format;
        if (effectiveFormat != PdfIncrementalXrefFormat.ClassicTable && effectiveFormat != PdfIncrementalXrefFormat.XrefStream) {
            throw new ArgumentOutOfRangeException(nameof(format), format, "Unsupported incremental cross-reference format.");
        }

        long serializedBytes = 0;
        foreach (SerializedObject item in serialized) {
            cancellationToken.ThrowIfCancellationRequested();
            serializedBytes = checked(serializedBytes + item.Bytes.LongLength);
            if (maximumOutputBytes.HasValue && pdf.LongLength + serializedBytes > maximumOutputBytes.Value) {
                throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The prepared PDF exceeds the configured output limit.", maximumOutputBytes,
                    limitName: nameof(PdfExternalSignatureOptions.MaxPreparedOutputBytes));
            }
        }
        long estimatedBytes = checked(pdf.LongLength + serializedBytes + (serialized.Count * 48L) + 512L);
        if (estimatedBytes > int.MaxValue) {
            throw new InvalidDataException("The incremental PDF exceeds the supported in-memory output limit.");
        }
        using var output = new MemoryStream((int)estimatedBytes);
        output.Write(pdf, 0, pdf.Length);
        EnsureLineBreak(output, pdf);

        int maximumObjectNumber = Math.Max(objects.Count == 0 ? 0 : objects.Keys.Max(), serialized.Max(static item => item.ObjectNumber));
        long? previousXrefOffset = security.LastStartXrefOffset;
        if (recoveredEntries is not null) {
            var sourceOffsets = recoveredEntries.ToDictionary(static entry => entry.ObjectNumber, entry => (long)objects[entry.ObjectNumber].SourceOffset);
            previousXrefOffset = WriteXref(output, objects, security, trailerRaw, effectiveFormat, recoveredEntries, sourceOffsets,
                ref maximumObjectNumber, security.InfoObjectNumber ?? 0, previousXrefOffset: null);
        }

        var offsets = new Dictionary<int, long>();
        for (int i = 0; i < serialized.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            SerializedObject item = serialized[i];
            offsets.Add(item.ObjectNumber, output.Position);
            output.Write(item.Bytes, 0, item.Bytes.Length);
            if (maximumOutputBytes.HasValue && output.Length > maximumOutputBytes.Value) {
                throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The prepared PDF exceeds the configured output limit.", maximumOutputBytes,
                    limitName: nameof(PdfExternalSignatureOptions.MaxPreparedOutputBytes));
            }
        }

        WriteXref(output, objects, security, trailerRaw, effectiveFormat,
            serialized.Select(static item => (item.ObjectNumber, item.Generation)).ToArray(), offsets,
            ref maximumObjectNumber, infoObjectNumberOverride ?? security.InfoObjectNumber ?? 0, previousXrefOffset);

        if (maximumOutputBytes.HasValue && output.Length > maximumOutputBytes.Value) {
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The prepared PDF exceeds the configured output limit.", maximumOutputBytes,
                    limitName: nameof(PdfExternalSignatureOptions.MaxPreparedOutputBytes));
        }
        cancellationToken.ThrowIfCancellationRequested();
        return output.ToArray();
    }

    /// <summary>Matches the final section rather than stream markers in an older revision or content.</summary>
    private static PdfIncrementalXrefFormat GetLastXrefFormat(byte[] pdf, PdfDocumentSecurityInfo security) {
        int offset = security.LastStartXrefOffset!.Value;
        while (offset >= 0 && offset < pdf.Length && (pdf[offset] == 0 || pdf[offset] == 9 || pdf[offset] == 10 ||
            pdf[offset] == 12 || pdf[offset] == 13 || pdf[offset] == 32)) offset++;
        if (offset >= 0 && offset <= pdf.Length - 4 && pdf[offset] == 'x' && pdf[offset + 1] == 'r' &&
            pdf[offset + 2] == 'e' && pdf[offset + 3] == 'f') return PdfIncrementalXrefFormat.ClassicTable;
        // Repaired inputs can have an invalid startxref pointer. Retain the existing fallback
        // for those inputs while honoring a final classic table after an older stream revision.
        return security.HasXrefStreams ? PdfIncrementalXrefFormat.XrefStream : PdfIncrementalXrefFormat.ClassicTable;
    }

    private static List<SerializedObject> SerializeObjects(
        Dictionary<int, PdfIndirectObject> objects,
        IEnumerable<int>? changedObjectNumbers,
        IReadOnlyList<(int ObjectNumber, byte[] Bytes)> rawObjects,
        PdfStandardSecurityHandler? encryptionHandler,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var contextObjects = new Dictionary<int, PdfIndirectObject>(objects);
        for (int i = 0; i < rawObjects.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!contextObjects.ContainsKey(rawObjects[i].ObjectNumber)) {
                contextObjects.Add(rawObjects[i].ObjectNumber, new PdfIndirectObject(rawObjects[i].ObjectNumber, 0, PdfNull.Instance));
            }
        }

        var rawByObjectNumber = new Dictionary<int, byte[]>();
        for (int i = 0; i < rawObjects.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (rawByObjectNumber.ContainsKey(rawObjects[i].ObjectNumber)) {
                throw new ArgumentException("Raw incremental objects must have unique object numbers.", nameof(rawObjects));
            }

            rawByObjectNumber.Add(rawObjects[i].ObjectNumber, rawObjects[i].Bytes);
        }

        int[] objectNumbers = (changedObjectNumbers ?? Array.Empty<int>())
            .Concat(rawByObjectNumber.Keys)
            .Distinct()
            .OrderBy(static objectNumber => objectNumber)
            .ToArray();
        var identityMap = contextObjects.Keys.ToDictionary(static objectNumber => objectNumber, static objectNumber => objectNumber);
        var context = new PdfPageExtractor.SerializationContext(
            identityMap,
            pagesObjectId: 0,
            new Dictionary<int, Dictionary<string, PdfObject>>(),
            contextObjects,
            preserveReferenceGenerations: true,
            preserveRawStringBytes: encryptionHandler is not null,
            cancellationToken: cancellationToken);
        var serialized = new List<SerializedObject>(objectNumbers.Length);
        for (int i = 0; i < objectNumbers.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            int objectNumber = objectNumbers[i];
            if (rawByObjectNumber.TryGetValue(objectNumber, out byte[]? rawBytes)) {
                serialized.Add(new SerializedObject(objectNumber, 0, rawBytes));
                continue;
            }

            if (!objects.TryGetValue(objectNumber, out PdfIndirectObject? indirect)) {
                throw new InvalidOperationException("PDF object " + objectNumber.ToString(CultureInfo.InvariantCulture) + " was changed but could not be found.");
            }

            PdfObject value = encryptionHandler is null
                ? indirect.Value
                : encryptionHandler.EncryptObject(objectNumber, indirect.Generation, indirect.Value, cancellationToken);
            serialized.Add(new SerializedObject(
                objectNumber,
                indirect.Generation,
                PdfObjectBytes.WrapIndirectObject(
                    objectNumber,
                    indirect.Generation,
                    PdfPageExtractor.SerializeObject(value, context))));
        }

        return serialized;
    }

    /// <summary>Writes one cross-reference section and returns its offset. Without a previous section it is the first of its chain.</summary>
    private static long WriteXref(
        Stream output,
        Dictionary<int, PdfIndirectObject> objects,
        PdfDocumentSecurityInfo security,
        string trailerRaw,
        PdfIncrementalXrefFormat format,
        (int ObjectNumber, int Generation)[] entries,
        Dictionary<int, long> offsets,
        ref int maximumObjectNumber,
        int infoObjectNumber,
        long? previousXrefOffset) {
        long xrefOffset = output.Position;
        string trailerEntries = BuildTrailerEntries(objects, security, trailerRaw, infoObjectNumber, previousXrefOffset);
        if (format == PdfIncrementalXrefFormat.ClassicTable) {
            WriteClassicXref(output, entries, offsets, maximumObjectNumber + 1, trailerEntries, includeFreeListHead: !previousXrefOffset.HasValue);
        } else {
            WriteXrefStream(output, entries, offsets, ++maximumObjectNumber, trailerEntries);
        }
        return xrefOffset;
    }

    private static void WriteClassicXref(
        Stream output,
        (int ObjectNumber, int Generation)[] entries,
        Dictionary<int, long> offsets,
        int size,
        string trailerEntries,
        bool includeFreeListHead) {
        long xrefOffset = output.Position;
        using var writer = CreateWriter(output);
        writer.WriteLine("xref");
        if (includeFreeListHead) {
            writer.WriteLine("0 1");
            writer.WriteLine("0000000000 65535 f ");
        }
        foreach ((int ObjectNumber, int Generation) item in entries) {
            writer.WriteLine(item.ObjectNumber.ToString(CultureInfo.InvariantCulture) + " 1");
            writer.WriteLine(offsets[item.ObjectNumber].ToString("0000000000", CultureInfo.InvariantCulture) + " " + item.Generation.ToString("00000", CultureInfo.InvariantCulture) + " n ");
        }

        writer.WriteLine("trailer");
        writer.WriteLine("<< /Size " + size.ToString(CultureInfo.InvariantCulture) + trailerEntries + " >>");
        writer.WriteLine("startxref");
        writer.WriteLine(xrefOffset.ToString(CultureInfo.InvariantCulture));
        writer.WriteLine("%%EOF");
        writer.Flush();
    }

    private static void WriteXrefStream(
        Stream output,
        (int ObjectNumber, int Generation)[] objectEntries,
        Dictionary<int, long> offsets,
        int xrefObjectNumber,
        string trailerEntries) {
        long xrefOffset = output.Position;
        offsets.Add(xrefObjectNumber, xrefOffset);
        var entries = objectEntries
            .Append((ObjectNumber: xrefObjectNumber, Generation: 0))
            .OrderBy(static item => item.ObjectNumber)
            .ToArray();
        byte[] streamBytes = BuildXrefStreamEntries(entries, offsets);
        int size = xrefObjectNumber + 1;
        string index = string.Join(" ", entries.Select(static item => item.ObjectNumber.ToString(CultureInfo.InvariantCulture) + " 1"));
        string dictionary = "<< /Type /XRef /Size " + size.ToString(CultureInfo.InvariantCulture) +
            " /W [1 8 2] /Index [" + index + "]" + trailerEntries +
            " /Length " + streamBytes.Length.ToString(CultureInfo.InvariantCulture) + " >>";

        using (var writer = CreateWriter(output)) {
            writer.WriteLine(xrefObjectNumber.ToString(CultureInfo.InvariantCulture) + " 0 obj");
            writer.WriteLine(dictionary);
            writer.WriteLine("stream");
            writer.Flush();
        }

        output.Write(streamBytes, 0, streamBytes.Length);
        using (var writer = CreateWriter(output)) {
            writer.WriteLine();
            writer.WriteLine("endstream");
            writer.WriteLine("endobj");
            writer.WriteLine("startxref");
            writer.WriteLine(xrefOffset.ToString(CultureInfo.InvariantCulture));
            writer.WriteLine("%%EOF");
            writer.Flush();
        }
    }

    private static byte[] BuildXrefStreamEntries(
        (int ObjectNumber, int Generation)[] entries,
        Dictionary<int, long> offsets) {
        var bytes = new byte[entries.Length * 11];
        for (int i = 0; i < entries.Length; i++) {
            int position = i * 11;
            bytes[position] = 1;
            WriteBigEndian(bytes, position + 1, offsets[entries[i].ObjectNumber], 8);
            WriteBigEndian(bytes, position + 9, entries[i].Generation, 2);
        }

        return bytes;
    }

    private static void WriteBigEndian(byte[] destination, int offset, long value, int length) {
        for (int i = length - 1; i >= 0; i--) {
            destination[offset + i] = (byte)(value & 0xFF);
            value >>= 8;
        }
    }

    private static string BuildTrailerEntries(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDocumentSecurityInfo security,
        string trailerRaw,
        int infoObjectNumber,
        long? previousXrefOffset) =>
        " /Root " + BuildExistingReference(objects, security.RootObjectNumber!.Value) +
        (infoObjectNumber > 0 ? " /Info " + BuildExistingReference(objects, infoObjectNumber) : string.Empty) +
        (security.EncryptObjectNumber.HasValue ? " /Encrypt " + BuildExistingReference(objects, security.EncryptObjectNumber.Value) : string.Empty) +
        (previousXrefOffset is long previous ? " /Prev " + previous.ToString(CultureInfo.InvariantCulture) : string.Empty) +
        ReadTrailerIdEntry(trailerRaw);

    private static string BuildExistingReference(Dictionary<int, PdfIndirectObject> objects, int objectNumber) {
        int generation = objects.TryGetValue(objectNumber, out PdfIndirectObject? indirect) ? indirect.Generation : 0;
        return PdfSyntaxEscaper.IndirectReference(objectNumber, generation);
    }

    internal static string ReadTrailerIdEntry(string trailerRaw) {
        int nameIndex = IndexOfName(trailerRaw, "ID");
        if (nameIndex < 0) {
            return string.Empty;
        }

        int start = trailerRaw.IndexOf('[', nameIndex);
        if (start < 0) {
            return string.Empty;
        }

        int depth = 0;
        for (int i = start; i < trailerRaw.Length; i++) {
            char current = trailerRaw[i];
            if (current == '(') {
                // Identifiers are often binary literal strings; brackets inside them are not array delimiters.
                i = SkipLiteralString(trailerRaw, i);
            } else if (current == '[') {
                depth++;
            } else if (current == ']' && --depth == 0) {
                return NormalizeIdEntry(" /ID " + trailerRaw.Substring(start, i - start + 1).Trim());
            }
        }

        return string.Empty;
    }

    // The trailer text holds one character per source byte, but output is written as ASCII. Re-emit the identifiers
    // as hex strings so bytes above 0x7F in a literal /ID survive unchanged.
    private static string NormalizeIdEntry(string entry) {
        try {
            if (PdfSyntax.ParseDictionaryEntries(entry).Get<PdfArray>("ID") is not PdfArray identifiers) return entry;
            var parts = new List<string>(identifiers.Items.Count);
            foreach (PdfObject identifier in identifiers.Items) {
                if (identifier is not PdfStringObj value) return entry;
                parts.Add(PdfSyntaxEscaper.HexString(value.RawBytes));
            }

            return " /ID [" + string.Join(" ", parts) + "]";
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            return entry;
        }
    }

    private static int SkipLiteralString(string value, int start) {
        int nesting = 0;
        for (int i = start; i < value.Length; i++) {
            char current = value[i];
            if (current == '\\') {
                i++;
            } else if (current == '(') {
                nesting++;
            } else if (current == ')' && --nesting == 0) {
                return i;
            }
        }

        return value.Length - 1;
    }

    private static int IndexOfName(string value, string name) {
        string token = "/" + name;
        int index = 0;
        while (index < value.Length) {
            int found = value.IndexOf(token, index, StringComparison.Ordinal);
            if (found < 0) {
                return -1;
            }

            int after = found + token.Length;
            if (after >= value.Length || IsDelimiter(value[after])) {
                return found;
            }

            index = after;
        }

        return -1;
    }

    private static bool IsDelimiter(char value) =>
        char.IsWhiteSpace(value) || value == '/' || value == '<' || value == '>' ||
        value == '[' || value == ']' || value == '(' || value == ')';

    private static void EnsureLineBreak(Stream output, byte[] pdf) {
        if (pdf.Length == 0 || (pdf[pdf.Length - 1] != (byte)'\n' && pdf[pdf.Length - 1] != (byte)'\r')) {
            output.WriteByte((byte)'\n');
        }
    }

    private static StreamWriter CreateWriter(Stream output) =>
        new(output, Encoding.ASCII, 1024, leaveOpen: true) { NewLine = "\n" };

    private sealed class SerializedObject {
        public SerializedObject(int objectNumber, int generation, byte[] bytes) {
            ObjectNumber = objectNumber;
            Generation = generation;
            Bytes = bytes;
        }

        public int ObjectNumber { get; }

        public int Generation { get; }

        public byte[] Bytes { get; }
    }
}
