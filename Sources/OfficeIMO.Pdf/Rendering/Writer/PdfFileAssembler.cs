using System.Globalization;
using System.Security.Cryptography;

namespace OfficeIMO.Pdf;

internal static class PdfFileAssembler {
    internal static byte[] Assemble(
        IReadOnlyList<PdfSerializedObject> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion = PdfFileVersion.Pdf14,
        string? trailerIdEntry = null,
        PdfFileForm form = PdfFileForm.ClassicTable,
        CancellationToken cancellationToken = default) {
        if (form != PdfFileForm.ClassicTable) {
            using var chunks = new PdfChunkedOutputStream();
            AssembleCore(chunks, objects, catalogId, infoId, fileVersion, trailerIdEntry, form, hashAssembledBuffer: false, cancellationToken);
            return chunks.ToArray(cancellationToken);
        }

        using var stream = CreateOutputMemoryStream(objects, catalogId, infoId, fileVersion, trailerIdEntry, cancellationToken);
        AssembleCore(stream, objects, catalogId, infoId, fileVersion, trailerIdEntry, form, hashAssembledBuffer: true, cancellationToken);
        return GetOutputBytes(stream, cancellationToken);
    }

    internal static long Assemble(
        Stream destination,
        IReadOnlyList<PdfSerializedObject> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion = PdfFileVersion.Pdf14,
        string? trailerIdEntry = null,
        PdfFileForm form = PdfFileForm.ClassicTable,
        CancellationToken cancellationToken = default) =>
        AssembleCore(destination, objects, catalogId, infoId, fileVersion, trailerIdEntry, form, hashAssembledBuffer: false, cancellationToken);

    /// <summary>
    /// Moves the packable objects into object streams that are numbered after them. The caller writes each object
    /// stream, so it can encrypt it.
    /// </summary>
    internal static List<PdfSerializedObject> PackObjects(
        IReadOnlyList<PdfSerializedObject> objects,
        int catalogId,
        Func<int, PdfObjectStreamPack, PdfSerializedObject> writeObjectStream,
        CancellationToken cancellationToken) {
        var result = new List<PdfSerializedObject>(objects);
        var pack = new PdfObjectStreamPack();
        for (int index = 0; index < objects.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (index + 1 == catalogId || objects[index].IsStream || !PdfObjectStreamPack.CanHold(objects[index].Length)) continue;
            using var bytes = new MemoryStream(checked((int)objects[index].Length));
            objects[index].CopyTo(bytes, hash: null, cancellationToken);
            pack.Add(index + 1, GetOutputBytes(bytes, cancellationToken));
            result[index] = PdfSerializedObject.InObjectStream(result.Count + 1, pack.Count - 1);
            if (pack.IsFull) result.Add(writeObjectStream(result.Count + 1, pack));
        }
        if (pack.Count > 0) result.Add(writeObjectStream(result.Count + 1, pack));
        return result;
    }

    private static long AssembleCore(
        Stream destination,
        IReadOnlyList<PdfSerializedObject> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        string? trailerIdEntry,
        PdfFileForm form,
        bool hashAssembledBuffer,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        Guard.FileVersion(fileVersion, nameof(fileVersion));
        Guard.NotNull(destination, nameof(destination));
        Guard.NotNull(objects, nameof(objects));
        if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));
        if (form != PdfFileForm.ClassicTable) fileVersion = RequireAtLeast(fileVersion, PdfFileVersion.Pdf15);
        if (form == PdfFileForm.ObjectStreams) {
            objects = PackObjects(objects, catalogId, (number, pack) =>
                PdfSerializedObject.FromBytes(PdfObjectBytes.Concat(pack.TakeStreamObject(number, cancellationToken))), cancellationToken);
        }

        byte[] header = PdfEncoding.Latin1GetBytes("%PDF-" + GetHeaderVersion(fileVersion) + "\n%\u00e2\u00e3\u00cf\u00d3\n");
        // An owned, empty memory stream holds exactly the hashed bytes once the objects are written, so it is
        // hashed in one call instead of once per object segment. Caller streams are hashed while they are written.
        using HashAlgorithm? fileIdHash = hashAssembledBuffer ? null : SHA256.Create();
        fileIdHash?.TransformBlock(header, 0, header.Length, header, 0);
        destination.Write(header, 0, header.Length);
        long written = header.LongLength;

        var offsets = new List<long>(objects.Count + 1) { 0L };
        for (int index = 0; index < objects.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            offsets.Add(written);
            PdfSerializedObject serializedObject = objects[index];
            serializedObject.CopyTo(destination, fileIdHash, cancellationToken);
            written = checked(written + serializedObject.Length);
        }

        byte[] fileId = fileIdHash is null
            ? HashAssembledBuffer((MemoryStream)destination, written, cancellationToken)
            : FinalizeFileId(fileIdHash);
        long xrefPos = written;
        byte[] trailerBytes = form == PdfFileForm.ClassicTable
            ? BuildTrailerBytes(offsets, catalogId, infoId, xrefPos, encryptionAssembly: null, fileId, trailerIdEntry, permanentFileId: null, cancellationToken)
            : BuildXrefStreamBytes(offsets, table => AddMembers(table, objects), catalogId, infoId, xrefPos,
                BuildTrailerEntries(encryptionAssembly: null, fileId, trailerIdEntry, permanentFileId: null), cancellationToken);
        WriteBytesCancellable(destination, trailerBytes, cancellationToken);
        return checked(written + trailerBytes.LongLength);
    }

    private static void AddMembers(PdfXrefStreamTable table, IReadOnlyList<PdfSerializedObject> objects) {
        for (int index = 0; index < objects.Count; index++) {
            PdfSerializedObject item = objects[index];
            if (item.ObjectStreamNumber > 0) table.SetMember(index + 1, item.ObjectStreamNumber, item.ObjectStreamIndex);
        }
    }

    internal static byte[] Assemble(
        IReadOnlyList<byte[]> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion = PdfFileVersion.Pdf14,
        PdfStandardEncryptionOptions? encryption = null,
        long objectMemoryLimitBytes = PdfObjectStore.DefaultMemoryLimitBytes,
        string? trailerIdEntry = null,
        PdfFileForm form = PdfFileForm.ClassicTable,
        CancellationToken cancellationToken = default) {
        if (form != PdfFileForm.ClassicTable) {
            using var chunks = new PdfChunkedOutputStream();
            Assemble(chunks, objects, catalogId, infoId, fileVersion, encryption, objectMemoryLimitBytes, trailerIdEntry, form, cancellationToken);
            return chunks.ToArray(cancellationToken);
        }

        using var stream = CreateOutputMemoryStream(objects, catalogId, infoId, fileVersion, encryption, trailerIdEntry, permanentFileId: null, cancellationToken);
        Assemble(stream, objects, catalogId, infoId, fileVersion, encryption, objectMemoryLimitBytes, trailerIdEntry, cancellationToken: cancellationToken);
        return GetOutputBytes(stream, cancellationToken);
    }

    internal static long Assemble(
        Stream destination,
        IReadOnlyList<byte[]> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion = PdfFileVersion.Pdf14,
        PdfStandardEncryptionOptions? encryption = null,
        long objectMemoryLimitBytes = PdfObjectStore.DefaultMemoryLimitBytes,
        string? trailerIdEntry = null,
        PdfFileForm form = PdfFileForm.ClassicTable,
        CancellationToken cancellationToken = default) =>
        AssembleWithEvidenceCore(
            destination,
            objects,
            catalogId,
            infoId,
            fileVersion,
            encryption,
            form,
            objectMemoryLimitBytes,
            trailerIdEntry,
            permanentFileId: null,
            cancellationToken,
            out _);

    internal static byte[] AssemblePreservingPermanentId(
        IReadOnlyList<byte[]> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        PdfStandardEncryptionOptions? encryption,
        byte[] permanentFileId,
        long objectMemoryLimitBytes = PdfObjectStore.DefaultMemoryLimitBytes,
        PdfFileForm form = PdfFileForm.ClassicTable,
        CancellationToken cancellationToken = default) {
        if (form != PdfFileForm.ClassicTable) {
            using var chunks = new PdfChunkedOutputStream();
            AssemblePreservingPermanentId(
                chunks, objects, catalogId, infoId, fileVersion, encryption, permanentFileId, objectMemoryLimitBytes, form, cancellationToken);
            return chunks.ToArray(cancellationToken);
        }

        using var stream = CreateOutputMemoryStream(objects, catalogId, infoId, fileVersion, encryption, trailerIdEntry: null, permanentFileId, cancellationToken);
        AssemblePreservingPermanentId(
            stream, objects, catalogId, infoId, fileVersion, encryption, permanentFileId, objectMemoryLimitBytes, form, cancellationToken);
        return GetOutputBytes(stream, cancellationToken);
    }

    internal static long AssemblePreservingPermanentId(
        Stream destination,
        IReadOnlyList<byte[]> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        PdfStandardEncryptionOptions? encryption,
        byte[] permanentFileId,
        long objectMemoryLimitBytes = PdfObjectStore.DefaultMemoryLimitBytes,
        PdfFileForm form = PdfFileForm.ClassicTable,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(permanentFileId, nameof(permanentFileId));
        return AssembleWithEvidenceCore(
            destination,
            objects,
            catalogId,
            infoId,
            fileVersion,
            encryption,
            form,
            objectMemoryLimitBytes,
            trailerIdEntry: null,
            permanentFileId,
            cancellationToken,
            out _);
    }

    internal static byte[] AssembleWithEvidence(
        IReadOnlyList<byte[]> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        PdfStandardEncryptionOptions? encryption,
        PdfFileForm form,
        long objectMemoryLimitBytes,
        CancellationToken cancellationToken,
        out PdfFileAssemblyBufferEvidence bufferEvidence) {
        if (form != PdfFileForm.ClassicTable) {
            // Object streams have no length until they are compressed, so the output cannot be sized up front.
            using var chunks = new PdfChunkedOutputStream();
            AssembleWithEvidence(chunks, objects, catalogId, infoId, fileVersion, encryption, form, objectMemoryLimitBytes, trailerIdEntry: null, cancellationToken, out bufferEvidence);
            return chunks.ToArray(cancellationToken);
        }

        using var stream = CreateOutputMemoryStream(objects, catalogId, infoId, fileVersion, encryption, trailerIdEntry: null, permanentFileId: null, cancellationToken);
        AssembleWithEvidence(stream, objects, catalogId, infoId, fileVersion, encryption, form, objectMemoryLimitBytes, trailerIdEntry: null, cancellationToken, out bufferEvidence);
        return GetOutputBytes(stream, cancellationToken);
    }

    internal static long AssembleWithEvidence(
        Stream destination,
        IReadOnlyList<byte[]> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        PdfStandardEncryptionOptions? encryption,
        PdfFileForm form,
        long objectMemoryLimitBytes,
        string? trailerIdEntry,
        CancellationToken cancellationToken,
        out PdfFileAssemblyBufferEvidence bufferEvidence) =>
        AssembleWithEvidenceCore(
            destination,
            objects,
            catalogId,
            infoId,
            fileVersion,
            encryption,
            form,
            objectMemoryLimitBytes,
            trailerIdEntry,
            permanentFileId: null,
            cancellationToken,
            out bufferEvidence);

    private static long AssembleWithEvidenceCore(
        Stream destination,
        IReadOnlyList<byte[]> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        PdfStandardEncryptionOptions? encryption,
        PdfFileForm form,
        long objectMemoryLimitBytes,
        string? trailerIdEntry,
        byte[]? permanentFileId,
        CancellationToken cancellationToken,
        out PdfFileAssemblyBufferEvidence bufferEvidence) {
        cancellationToken.ThrowIfCancellationRequested();
        Guard.FileVersion(fileVersion, nameof(fileVersion));
        Guard.NotNull(destination, nameof(destination));
        Guard.NotNull(objects, nameof(objects));
        if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));
        if (objectMemoryLimitBytes < 0L) throw new ArgumentOutOfRangeException(nameof(objectMemoryLimitBytes), objectMemoryLimitBytes, "PDF object-buffer memory limit cannot be negative.");

        long sourceRetainedBytes = GetRetainedMemoryBytes(objects, cancellationToken);
        long sourcePeakRetainedBytes = GetPeakRetainedMemoryBytes(objects, cancellationToken);
        long largestObjectBytes = GetLargestObjectBytes(objects, cancellationToken);
        bool sourceSpilled = objects is PdfObjectStore sourceStore && sourceStore.IsSpilled;
        PdfPackedObjectList? packed = null;
        if (form != PdfFileForm.ClassicTable) fileVersion = RequireAtLeast(fileVersion, PdfFileVersion.Pdf15);
        // Members are packed before encryption: an encrypted object stream protects the strings inside it.
        if (form == PdfFileForm.ObjectStreams) objects = packed = new PdfPackedObjectList(objects, catalogId, cancellationToken);
        using PdfEncryptionAssembly? encryptionAssembly = encryption == null
            ? null
            : PdfStandardSecurityWriter.Encrypt(objects, encryption, objectMemoryLimitBytes, cancellationToken);
        if (encryptionAssembly != null) {
            fileVersion = RequireAtLeast(fileVersion, GetMinimumEncryptionVersion(encryption!.Algorithm));
            objects = encryptionAssembly.Objects;
            largestObjectBytes = GetLargestObjectBytes(objects, cancellationToken);
        }

        long assemblyPeakRetainedBytes = encryptionAssembly == null
            ? sourcePeakRetainedBytes
            : AddWithoutOverflow(sourceRetainedBytes, GetPeakRetainedMemoryBytes(objects, cancellationToken));
        bool assemblySpilled = sourceSpilled || objects is PdfObjectStore assemblyStore && assemblyStore.IsSpilled;
        byte[] header = PdfEncoding.Latin1GetBytes("%PDF-" + GetHeaderVersion(fileVersion) + "\n%\u00e2\u00e3\u00cf\u00d3\n");
        using HashAlgorithm? fileIdHash = encryptionAssembly == null ? SHA256.Create() : null;
        fileIdHash?.TransformBlock(header, 0, header.Length, header, 0);
        destination.Write(header, 0, header.Length);
        long written = header.LongLength;

        var offsets = new List<long> { 0L };
        for (int i = 0; i < objects.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            offsets.Add(written);
            long copied = objects == packed
                ? packed.CopyTo(i, destination, fileIdHash, cancellationToken)
                : CopyObject(objects, i, destination, fileIdHash, cancellationToken);
            // An object stream has no length until it is written.
            largestObjectBytes = Math.Max(largestObjectBytes, copied);
            written += copied;
        }
        bufferEvidence = new PdfFileAssemblyBufferEvidence(
            assemblyPeakRetainedBytes,
            assemblySpilled,
            isForwardOnlyObjectSerialization: false,
            largestSerializedObjectBytes: largestObjectBytes);

        byte[] fileId = encryptionAssembly?.FileId ?? FinalizeFileId(fileIdHash!);

        byte[] fileEnd = form == PdfFileForm.ClassicTable
            ? BuildTrailerBytes(offsets, catalogId, infoId, written, encryptionAssembly, fileId, trailerIdEntry, permanentFileId, cancellationToken)
            : BuildXrefStreamBytes(offsets, table => packed?.AddMembersTo(table), catalogId, infoId, written, BuildTrailerEntries(encryptionAssembly, fileId, trailerIdEntry, permanentFileId), cancellationToken);
        WriteBytesCancellable(destination, fileEnd, cancellationToken);
        return written + fileEnd.LongLength;
    }

    internal static long CopyObject(
        IReadOnlyList<byte[]> objects,
        int index,
        Stream destination,
        HashAlgorithm? hash,
        CancellationToken cancellationToken) {
        if (objects is PdfObjectStore store) {
            store.CopyTo(index, destination, hash, cancellationToken);
            return store.GetLength(index);
        }

        byte[] serialized = objects[index];
        WriteBytesCancellable(destination, serialized, cancellationToken, hash);
        return serialized.LongLength;
    }

    private static byte[] BuildXrefStreamBytes(
        List<long> offsets,
        Action<PdfXrefStreamTable> addMembers,
        int catalogId,
        int infoId,
        long position,
        string trailerEntries,
        CancellationToken cancellationToken) {
        var table = new PdfXrefStreamTable();
        for (int objectNumber = 1; objectNumber < offsets.Count; objectNumber++) table.SetOffset(objectNumber, offsets[objectNumber]);
        addMembers(table);
        return table.BuildFileEnd(position, catalogId, infoId, trailerEntries, cancellationToken);
    }

    internal static void WriteBytesCancellable(Stream destination, byte[] bytes, CancellationToken cancellationToken, HashAlgorithm? fileIdHash = null) {
        for (int offset = 0; offset < bytes.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(64 * 1024, bytes.Length - offset);
            fileIdHash?.TransformBlock(bytes, offset, count, bytes, offset);
            destination.Write(bytes, offset, count);
            offset += count;
        }
        cancellationToken.ThrowIfCancellationRequested();
    }

    internal static byte[] BuildTrailerBytes(
        List<long> offsets,
        int catalogId,
        int infoId,
        long xrefPos,
        PdfEncryptionAssembly? encryptionAssembly,
        byte[] fileId,
        string? trailerIdEntry,
        byte[]? permanentFileId,
        CancellationToken cancellationToken) {
        int objectCount = offsets.Count - 1;
        var trailer = new StringBuilder(checked(XrefSectionHeaderLength(objectCount) + objectCount * XrefEntryLength + 256));
        trailer.Append("xref\n");
        trailer.Append("0 ").Append((objectCount + 1).ToString(CultureInfo.InvariantCulture)).Append('\n');
        trailer.Append("0000000000 65535 f \n");
        for (int i = 1; i <= objectCount; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            AppendXrefOffset(trailer, offsets[i]);
            trailer.Append(" 00000 n \n");
        }

        trailer.Append(BuildTrailerDictionary(objectCount, catalogId, infoId, xrefPos, encryptionAssembly, fileId, trailerIdEntry, permanentFileId));
        byte[] bytes = new byte[trailer.Length];
        char[] characters = new char[Math.Min(64 * 1024, trailer.Length)];
        for (int offset = 0; offset < trailer.Length; offset += characters.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(characters.Length, trailer.Length - offset);
            trailer.CopyTo(offset, characters, 0, count);
            Encoding.ASCII.GetBytes(characters, 0, count, bytes, offset);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return bytes;
    }

    private static MemoryStream CreateOutputMemoryStream(
        IReadOnlyList<byte[]> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        PdfStandardEncryptionOptions? encryption,
        string? trailerIdEntry,
        byte[]? permanentFileId,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        // Encryption may materialize a second object store. Keep the output buffer lazy
        // until that work has finished so encrypted output does not acquire a new peak.
        if (objects is null || encryption is not null) return new MemoryStream();
        PdfObjectStore? objectStore = objects as PdfObjectStore;
        return CreateOutputMemoryStreamCore(
            objects.Count,
            index => objectStore is null ? objects[index].LongLength : objectStore.GetLength(index),
            catalogId,
            infoId,
            fileVersion,
            trailerIdEntry,
            permanentFileId,
            cancellationToken);
    }

    private static MemoryStream CreateOutputMemoryStream(
        IReadOnlyList<PdfSerializedObject> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        string? trailerIdEntry,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        Guard.NotNull(objects, nameof(objects));
        return CreateOutputMemoryStreamCore(
            objects.Count,
            index => objects[index].Length,
            catalogId,
            infoId,
            fileVersion,
            trailerIdEntry,
            permanentFileId: null,
            cancellationToken);
    }

    private static MemoryStream CreateOutputMemoryStreamCore(
        int objectCount,
        Func<int, long> getObjectLength,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        string? trailerIdEntry,
        byte[]? permanentFileId,
        CancellationToken cancellationToken) {
        PdfFileAssemblyLayout layout = CreateAssemblyLayout(
            objectCount,
            getObjectLength,
            catalogId,
            infoId,
            fileVersion,
            trailerIdEntry,
            permanentFileId,
            cancellationToken);
        if (layout.TotalLength > int.MaxValue) {
            throw new InvalidDataException("The assembled PDF exceeds the supported in-memory result size.");
        }
        return new MemoryStream((int)layout.TotalLength);
    }

    internal static long GetAssembledLength(
        IReadOnlyList<PdfSerializedObject> objects,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion = PdfFileVersion.Pdf14,
        string? trailerIdEntry = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(objects, nameof(objects));
        return CreateAssemblyLayout(
            objects.Count,
            index => objects[index].Length,
            catalogId,
            infoId,
            fileVersion,
            trailerIdEntry,
            permanentFileId: null,
            cancellationToken).TotalLength;
    }

    private static PdfFileAssemblyLayout CreateAssemblyLayout(
        int objectCount,
        Func<int, long> getObjectLength,
        int catalogId,
        int infoId,
        PdfFileVersion fileVersion,
        string? trailerIdEntry,
        byte[]? permanentFileId,
        CancellationToken cancellationToken) {
        long written = PdfEncoding.Latin1GetBytes("%PDF-" + GetHeaderVersion(fileVersion) + "\n%\u00e2\u00e3\u00cf\u00d3\n").LongLength;
        var offsets = new List<long>(objectCount + 1) { 0L };
        for (int index = 0; index < objectCount; index++) {
            if ((index & 127) == 0) cancellationToken.ThrowIfCancellationRequested();
            offsets.Add(written);
            long objectLength = getObjectLength(index);
            if (objectLength < 0L || written > long.MaxValue - objectLength) {
                throw new InvalidDataException("The assembled PDF exceeds the supported output size.");
            }
            written += objectLength;
        }

        byte[] placeholderId = new byte[16];
        long trailerLength = MeasureTrailerLength(offsets, catalogId, infoId, written, placeholderId, trailerIdEntry, permanentFileId, cancellationToken);
        if (written > long.MaxValue - trailerLength) {
            throw new InvalidDataException("The assembled PDF exceeds the supported output size.");
        }
        return new PdfFileAssemblyLayout(written + trailerLength);
    }

    private static byte[] GetOutputBytes(MemoryStream stream, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] buffer = stream.GetBuffer();
        int length = checked((int)stream.Length);
        if (length == buffer.Length) return buffer;
        var result = new byte[length];
        for (int offset = 0; offset < length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(64 * 1024, length - offset);
            Buffer.BlockCopy(buffer, offset, result, offset, count);
            offset += count;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return result;
    }

    private readonly struct PdfFileAssemblyLayout {
        internal PdfFileAssemblyLayout(long totalLength) {
            TotalLength = totalLength;
        }

        internal long TotalLength { get; }
    }

    private static long GetRetainedMemoryBytes(IReadOnlyList<byte[]> objects, CancellationToken cancellationToken) {
        if (objects is PdfObjectStore store) return store.RetainedMemoryBytes;
        long total = 0L;
        for (int index = 0; index < objects.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            total = AddWithoutOverflow(total, objects[index].LongLength);
        }
        return total;
    }

    private static long GetPeakRetainedMemoryBytes(IReadOnlyList<byte[]> objects, CancellationToken cancellationToken) =>
        objects is PdfObjectStore store ? store.PeakRetainedMemoryBytes : GetRetainedMemoryBytes(objects, cancellationToken);

    private static long GetLargestObjectBytes(IReadOnlyList<byte[]> objects, CancellationToken cancellationToken) {
        long largest = 0L;
        if (objects is PdfObjectStore store) {
            for (int index = 0; index < store.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                largest = Math.Max(largest, store.GetLength(index));
            }
            return largest;
        }
        for (int index = 0; index < objects.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            largest = Math.Max(largest, objects[index].LongLength);
        }
        return largest;
    }

    private static long AddWithoutOverflow(long left, long right) =>
        left > long.MaxValue - right ? long.MaxValue : left + right;

    // Each in-use cross-reference entry is a ten-digit offset followed by " 00000 n \n".
    private const int XrefEntryLength = 20;

    private static int XrefSectionHeaderLength(int objectCount) =>
        "xref\n".Length + "0 ".Length + (objectCount + 1).ToString(CultureInfo.InvariantCulture).Length + 1 + XrefEntryLength;

    private static string BuildTrailerDictionary(
        int objectCount,
        int catalogId,
        int infoId,
        long xrefPos,
        PdfEncryptionAssembly? encryptionAssembly,
        byte[] fileId,
        string? trailerIdEntry,
        byte[]? permanentFileId) =>
        "trailer\n"
        + "<< /Size " + (objectCount + 1).ToString(CultureInfo.InvariantCulture)
        + " /Root " + PdfSyntaxEscaper.IndirectReference(catalogId)
        + (infoId > 0 ? " /Info " + PdfSyntaxEscaper.IndirectReference(infoId) : string.Empty)
        + BuildTrailerEntries(encryptionAssembly, fileId, trailerIdEntry, permanentFileId) + " >>\n"
        + "startxref\n" + xrefPos.ToString(CultureInfo.InvariantCulture) + "\n%%EOF\n";

    // Matches offset.ToString("0000000000") without a string per object.
    private static void AppendXrefOffset(StringBuilder builder, long offset) {
        if (offset < 0L || offset > 9999999999L) {
            builder.Append(offset.ToString("0000000000", CultureInfo.InvariantCulture));
            return;
        }

        long divisor = 1000000000L;
        for (int digit = 0; digit < 10; digit++) {
            builder.Append((char)('0' + (int)(offset / divisor % 10L)));
            divisor /= 10L;
        }
    }

    /// <summary>The byte length <see cref="BuildTrailerBytes"/> produces, without building the cross-reference text.</summary>
    private static long MeasureTrailerLength(
        List<long> offsets,
        int catalogId,
        int infoId,
        long xrefPos,
        byte[] fileId,
        string? trailerIdEntry,
        byte[]? permanentFileId,
        CancellationToken cancellationToken) {
        int objectCount = offsets.Count - 1;
        long length = XrefSectionHeaderLength(objectCount);
        for (int i = 1; i <= objectCount; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            long offset = offsets[i];
            length += offset < 0L || offset > 9999999999L
                ? offset.ToString("0000000000", CultureInfo.InvariantCulture).Length + XrefEntryLength - 10
                : XrefEntryLength;
        }

        string dictionary = BuildTrailerDictionary(objectCount, catalogId, infoId, xrefPos, encryptionAssembly: null, fileId, trailerIdEntry, permanentFileId);
        cancellationToken.ThrowIfCancellationRequested();
        return length + dictionary.Length;
    }

    internal static string BuildTrailerEntries(
        PdfEncryptionAssembly? encryptionAssembly,
        byte[] fileId,
        string? trailerIdEntry,
        byte[]? permanentFileId) {
        if (encryptionAssembly == null && !string.IsNullOrWhiteSpace(trailerIdEntry)) {
            return trailerIdEntry!;
        }

        string id = PdfSyntaxEscaper.HexString(fileId);
        string encryptionEntry = encryptionAssembly == null
            ? string.Empty
            : " /Encrypt " + PdfSyntaxEscaper.IndirectReference(encryptionAssembly.EncryptionObjectNumber);
        string permanentId = permanentFileId == null ? id : PdfSyntaxEscaper.HexString(permanentFileId);
        return encryptionEntry + " /ID [" + permanentId + " " + id + "]";
    }

    private static byte[] HashAssembledBuffer(MemoryStream stream, long length, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] buffer = stream.GetBuffer();
        int count = checked((int)length);
        const int CancellableChunk = 1024 * 1024;
        if (cancellationToken.CanBeCanceled && count > CancellableChunk) {
            using HashAlgorithm chunked = SHA256.Create();
            for (int offset = 0; offset < count;) {
                cancellationToken.ThrowIfCancellationRequested();
                int chunk = Math.Min(CancellableChunk, count - offset);
                chunked.TransformBlock(buffer, offset, chunk, buffer, offset);
                offset += chunk;
            }
            return FinalizeFileId(chunked);
        }

        var fileId = new byte[16];
#if NET8_0_OR_GREATER
        Span<byte> fullHash = stackalloc byte[32];
        SHA256.HashData(buffer.AsSpan(0, count), fullHash);
        fullHash.Slice(0, fileId.Length).CopyTo(fileId);
#else
        using HashAlgorithm hash = SHA256.Create();
        byte[] fullHash = hash.ComputeHash(buffer, 0, count);
        Buffer.BlockCopy(fullHash, 0, fileId, 0, fileId.Length);
#endif
        return fileId;
    }

    private static byte[] FinalizeFileId(HashAlgorithm hash) {
        hash.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
        byte[] fullHash = hash.Hash ?? throw new InvalidOperationException("Unable to calculate the PDF trailer file identifier.");
        var fileId = new byte[16];
        Buffer.BlockCopy(fullHash, 0, fileId, 0, fileId.Length);
        return fileId;
    }

    private static PdfFileVersion GetMinimumEncryptionVersion(PdfStandardEncryptionAlgorithm algorithm) {
        switch (algorithm) {
            case PdfStandardEncryptionAlgorithm.Aes256:
                return PdfFileVersion.Pdf20;
            case PdfStandardEncryptionAlgorithm.Aes128:
                return PdfFileVersion.Pdf16;
            case PdfStandardEncryptionAlgorithm.LegacyRc4:
                return PdfFileVersion.Pdf14;
            default:
                throw new ArgumentOutOfRangeException(nameof(algorithm), algorithm, "Unsupported PDF Standard encryption algorithm.");
        }
    }

    internal static string GetHeaderVersion(PdfFileVersion fileVersion) {
        switch (fileVersion) {
            case PdfFileVersion.Pdf14:
                return "1.4";
            case PdfFileVersion.Pdf15:
                return "1.5";
            case PdfFileVersion.Pdf16:
                return "1.6";
            case PdfFileVersion.Pdf17:
                return "1.7";
            case PdfFileVersion.Pdf20:
                return "2.0";
            default:
                Guard.FileVersion(fileVersion, nameof(fileVersion));
                return "1.4";
        }
    }

    internal static PdfFileVersion RequireAtLeast(PdfFileVersion fileVersion, PdfFileVersion minimumVersion) {
        Guard.FileVersion(fileVersion, nameof(fileVersion));
        Guard.FileVersion(minimumVersion, nameof(minimumVersion));
        return fileVersion < minimumVersion ? minimumVersion : fileVersion;
    }

    /// <summary>Honours catalog version upgrades while preventing a catalog entry from lowering the header version.</summary>
    internal static PdfFileVersion ResolveFileVersion(string? headerVersion, string? catalogVersion) =>
        RequireAtLeast(ParseHeaderVersionOrDefault(headerVersion), ParseHeaderVersionOrDefault(catalogVersion));

    internal static PdfFileVersion ParseHeaderVersionOrDefault(string? headerVersion) {
        switch (headerVersion) {
            case "1.5":
                return PdfFileVersion.Pdf15;
            case "1.6":
                return PdfFileVersion.Pdf16;
            case "1.7":
                return PdfFileVersion.Pdf17;
            case "2.0":
                return PdfFileVersion.Pdf20;
            default:
                return PdfFileVersion.Pdf14;
        }
    }
}

internal readonly struct PdfFileAssemblyBufferEvidence {
    internal PdfFileAssemblyBufferEvidence(
        long peakRetainedObjectBytes,
        bool objectBufferSpilled,
        bool isForwardOnlyObjectSerialization,
        long largestSerializedObjectBytes) {
        PeakRetainedObjectBytes = peakRetainedObjectBytes;
        ObjectBufferSpilled = objectBufferSpilled;
        IsForwardOnlyObjectSerialization = isForwardOnlyObjectSerialization;
        LargestSerializedObjectBytes = largestSerializedObjectBytes;
    }

    internal long PeakRetainedObjectBytes { get; }
    internal bool ObjectBufferSpilled { get; }
    internal bool IsForwardOnlyObjectSerialization { get; }
    internal long LargestSerializedObjectBytes { get; }
}
