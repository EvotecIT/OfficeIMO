using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>Assembles a classic-cross-reference PDF using the two-section layout and hint tables defined by PDF 1.7 Appendix F.</summary>
internal static class PdfLinearizationFileAssembler {
    private const int FixedIntegerWidth = 20;

    internal static byte[] Assemble(
        Dictionary<int, PdfIndirectObject> objects,
        int catalogObjectNumber,
        int? infoObjectNumber,
        byte[] sourcePdf,
        string trailerIdEntry,
        PdfOptimizationOptions options) {
        options.CancellationToken.ThrowIfCancellationRequested();
        PdfLinearizationPlan plan = PdfLinearizationPlanner.Create(objects, catalogObjectNumber);
        Numbering numbering = CreateNumbering(plan, infoObjectNumber);
        SerializedObjects serialized = Serialize(objects, plan, numbering, options);

        byte[] header = PdfEncoding.Latin1GetBytes(
            "%PDF-" + PdfFileAssembler.GetHeaderVersion(PdfFileAssembler.ParseHeaderVersionOrDefault(PdfSyntax.GetHeaderVersion(sourcePdf))) + "\n%\u00e2\u00e3\u00cf\u00d3\n");

        byte[] placeholderLinearization = BuildLinearizationDictionary(numbering.LinearizationObjectId, 0, 0, 0, numbering.FirstPageObjectId, 0, plan.PageObjectNumbers.Count, 0);
        byte[] placeholderFirstXref = BuildFirstPageXref(
            numbering.FirstGroupStart,
            numbering.FirstGroupCount,
            new Dictionary<int, long>(),
            numbering.TotalObjectCount + 1,
            0,
            numbering.CatalogObjectId,
            numbering.InfoObjectId,
            trailerIdEntry);

        long linearizationOffset = header.LongLength;
        long firstXrefOffset = linearizationOffset + placeholderLinearization.LongLength;
        long catalogOffset = firstXrefOffset + placeholderFirstXref.LongLength;
        long hintOffset = catalogOffset + serialized.DocumentObjects.Sum(static item => item.Bytes.LongLength);

        // Hint-table offsets at or after /H are stored as if the hint stream were absent;
        // readers add its declared length when resolving them (PDF 1.7, F.3).
        long rawFirstPageOffset = hintOffset;
        PageHintData pageHints = BuildPageHints(plan, numbering, serialized, rawFirstPageOffset);
        byte[] hintData = PdfObjectBytes.Concat(pageHints.PageOffsetTable, pageHints.SharedObjectTable, pageHints.OutlineTable);
        string hintDictionary = "<< /Length " + hintData.Length.ToString(CultureInfo.InvariantCulture) +
            " /S " + pageHints.PageOffsetTable.Length.ToString(CultureInfo.InvariantCulture) +
            (pageHints.OutlineTable.Length == 0 ? string.Empty
                : " /O " + (pageHints.PageOffsetTable.Length + pageHints.SharedObjectTable.Length).ToString(CultureInfo.InvariantCulture)) + " >>";
        byte[] hintObject = PdfObjectBytes.WrapStreamObject(numbering.HintObjectId, hintDictionary, hintData);
        long hintLength = hintObject.LongLength;

        long firstPageOffset = rawFirstPageOffset + hintLength;
        var objectOffsets = new Dictionary<int, long> {
            [numbering.LinearizationObjectId] = linearizationOffset,
            [numbering.HintObjectId] = hintOffset
        };

        long position = catalogOffset;
        RecordOffsets(serialized.DocumentObjects, objectOffsets, ref position);
        position = firstPageOffset;
        RecordOffsets(serialized.PageGroups[0], objectOffsets, ref position);
        long firstPageEnd = position;
        for (int pageIndex = 1; pageIndex < serialized.PageGroups.Count; pageIndex++) {
            RecordOffsets(serialized.PageGroups[pageIndex], objectOffsets, ref position);
        }

        RecordOffsets(serialized.SharedObjects, objectOffsets, ref position);
        RecordOffsets(serialized.OutlineObjects, objectOffsets, ref position);
        RecordOffsets(serialized.RemainingObjects, objectOffsets, ref position);
        long mainXrefOffset = position;
        byte[] mainXref = BuildMainXref(numbering.FirstGroupStart, objectOffsets, firstXrefOffset, trailerIdEntry);
        long fileLength = mainXrefOffset + mainXref.LongLength;
        long mainXrefFirstEntryOffset = mainXrefOffset + (
            "xref\n0 " + numbering.FirstGroupStart.ToString(CultureInfo.InvariantCulture) + "\n").Length;

        byte[] linearization = BuildLinearizationDictionary(
            numbering.LinearizationObjectId,
            fileLength,
            hintOffset,
            hintLength,
            numbering.FirstPageObjectId,
            firstPageEnd,
            plan.PageObjectNumbers.Count,
            mainXrefFirstEntryOffset);
        byte[] firstXref = BuildFirstPageXref(
            numbering.FirstGroupStart,
            numbering.FirstGroupCount,
            objectOffsets,
            numbering.TotalObjectCount + 1,
            mainXrefOffset,
            numbering.CatalogObjectId,
            numbering.InfoObjectId,
            trailerIdEntry);
        if (linearization.Length != placeholderLinearization.Length || firstXref.Length != placeholderFirstXref.Length) {
            throw new InvalidOperationException("Linearized PDF fixed-width planning changed between assembly passes.");
        }
        if (options.MaxOutputBytes.HasValue && fileLength > options.MaxOutputBytes.Value) {
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The optimized PDF exceeded the configured output limit while it was being serialized.");
        }

        using var output = new MemoryStream(checked((int)fileLength));
        using var boundedOutput = new PdfBoundedWriteStream(
            output,
            options.MaxOutputBytes,
            "The optimized PDF exceeded the configured output limit while it was being serialized.");
        Write(boundedOutput, header);
        Write(boundedOutput, linearization);
        Write(boundedOutput, firstXref);
        WriteGroup(boundedOutput, serialized.DocumentObjects, options.CancellationToken);
        Write(boundedOutput, hintObject);
        WriteGroup(boundedOutput, serialized.PageGroups[0], options.CancellationToken);
        for (int pageIndex = 1; pageIndex < serialized.PageGroups.Count; pageIndex++) {
            WriteGroup(boundedOutput, serialized.PageGroups[pageIndex], options.CancellationToken);
        }
        WriteGroup(boundedOutput, serialized.SharedObjects, options.CancellationToken);
        WriteGroup(boundedOutput, serialized.OutlineObjects, options.CancellationToken);
        WriteGroup(boundedOutput, serialized.RemainingObjects, options.CancellationToken);
        options.CancellationToken.ThrowIfCancellationRequested();
        Write(boundedOutput, mainXref);
        if (output.Position != fileLength) throw new InvalidOperationException("Linearized PDF output length did not match its /L parameter.");
        options.CancellationToken.ThrowIfCancellationRequested();
        return output.ToArray();
    }

    private static Numbering CreateNumbering(PdfLinearizationPlan plan, int? infoObjectNumber) {
        var numberMap = new Dictionary<int, int>();
        int next = 1;
        for (int pageIndex = 1; pageIndex < plan.PageGroups.Count; pageIndex++) {
            foreach (int sourceId in plan.PageGroups[pageIndex]) numberMap[sourceId] = next++;
        }
        foreach (int sourceId in plan.SharedObjects) numberMap[sourceId] = next++;
        foreach (int sourceId in plan.OutlineObjects) numberMap[sourceId] = next++;
        foreach (int sourceId in plan.RemainingObjects) numberMap[sourceId] = next++;
        int firstGroupStart = next;
        int linearizationObjectId = next++;
        foreach (int sourceId in plan.DocumentObjects) numberMap[sourceId] = next++;
        int catalogObjectId = numberMap[plan.CatalogObjectNumber];
        foreach (int sourceId in plan.PageGroups[0]) numberMap[sourceId] = next++;
        int firstPageObjectId = numberMap[plan.PageObjectNumbers[0]];
        int hintObjectId = next++;
        // The planner retains standalone source objects in RemainingObjects, including trailer Info.
        int infoObjectId = infoObjectNumber.HasValue ? numberMap[infoObjectNumber.Value] : 0;
        return new Numbering(numberMap, infoObjectId, firstGroupStart, linearizationObjectId, catalogObjectId, firstPageObjectId, hintObjectId, next - 1);
    }

    private static SerializedObjects Serialize(
        Dictionary<int, PdfIndirectObject> objects,
        PdfLinearizationPlan plan,
        Numbering numbering,
        PdfOptimizationOptions options) {
        var context = new PdfPageExtractor.SerializationContext(
            numbering.NumberMap,
            pagesObjectId: 0,
            new Dictionary<int, Dictionary<string, PdfObject>>(),
            objects,
            cancellationToken: options.CancellationToken);

        long retainedBytes = 0L;
        byte[] SerializeObject(int sourceId) {
            options.CancellationToken.ThrowIfCancellationRequested();
            byte[] bytes = PdfPageExtractor.SerializeIndirectObject(
                numbering.NumberMap[sourceId],
                objects[sourceId].Value,
                context);
            retainedBytes = AddRetainedBytes(retainedBytes, bytes.LongLength, options.MaxOutputBytes);
            return bytes;
        }

        IReadOnlyList<SerializedObject> SerializeGroup(IReadOnlyList<int> sourceGroup) {
            var serializedGroup = new List<SerializedObject>(sourceGroup.Count);
            foreach (int sourceId in sourceGroup) {
                serializedGroup.Add(new SerializedObject(numbering.NumberMap[sourceId], sourceId, SerializeObject(sourceId)));
            }
            return serializedGroup.AsReadOnly();
        }

        var pageGroups = new List<IReadOnlyList<SerializedObject>>(plan.PageGroups.Count);
        foreach (IReadOnlyList<int> sourceGroup in plan.PageGroups) pageGroups.Add(SerializeGroup(sourceGroup));
        return new SerializedObjects(SerializeGroup(plan.DocumentObjects), pageGroups.AsReadOnly(), SerializeGroup(plan.SharedObjects),
            SerializeGroup(plan.OutlineObjects), SerializeGroup(plan.RemainingObjects));
    }

    private static long AddRetainedBytes(long current, long added, long? maximumOutputBytes) {
        long total = checked(current + added);
        if (maximumOutputBytes.HasValue && total > maximumOutputBytes.Value) {
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The optimized PDF exceeded the configured output limit while it was being serialized.");
        }
        return total;
    }

    private static PageHintData BuildPageHints(
        PdfLinearizationPlan plan,
        Numbering numbering,
        SerializedObjects serialized,
        long rawFirstPageOffset) {
        int pageCount = serialized.PageGroups.Count;
        var objectCounts = new uint[pageCount];
        var pageLengths = new uint[pageCount];
        var sharedIdentifiers = new List<uint>[pageCount];
        var sharedIdentifierBySourceId = new Dictionary<int, uint>();
        var sharedGroupLengths = new List<uint>();

        uint sharedIndex = 0;
        foreach (SerializedObject item in serialized.PageGroups[0]) {
            sharedIdentifierBySourceId[item.SourceId] = sharedIndex++;
            sharedGroupLengths.Add(checked((uint)item.Bytes.Length));
        }
        foreach (SerializedObject item in serialized.SharedObjects) {
            sharedIdentifierBySourceId[item.SourceId] = sharedIndex++;
            sharedGroupLengths.Add(checked((uint)item.Bytes.Length));
        }

        for (int pageIndex = 0; pageIndex < pageCount; pageIndex++) {
            objectCounts[pageIndex] = checked((uint)serialized.PageGroups[pageIndex].Count);
            pageLengths[pageIndex] = checked((uint)serialized.PageGroups[pageIndex].Sum(static item => item.Bytes.Length));
            var identifiers = new List<uint>();
            if (pageIndex > 0) {
                foreach (SerializedObject item in serialized.PageGroups[0]) {
                    if (plan.ReachableByPage[pageIndex].Contains(item.SourceId)) identifiers.Add(sharedIdentifierBySourceId[item.SourceId]);
                }
                foreach (SerializedObject item in serialized.SharedObjects) {
                    if (plan.ReachableByPage[pageIndex].Contains(item.SourceId)) identifiers.Add(sharedIdentifierBySourceId[item.SourceId]);
                }
            }
            sharedIdentifiers[pageIndex] = identifiers;
        }

        byte[] pageOffsetTable = BuildPageOffsetHintTable(objectCounts, pageLengths, sharedIdentifiers, checked((uint)rawFirstPageOffset));
        long rawSharedOffset = rawFirstPageOffset + pageLengths.Aggregate(0L, static (sum, length) => sum + length);
        byte[] sharedObjectTable = BuildSharedObjectHintTable(
            sharedGroupLengths,
            checked((uint)serialized.PageGroups[0].Count),
            serialized.SharedObjects.Count > 0 ? checked((uint)serialized.SharedObjects[0].ObjectId) : 0U,
            serialized.SharedObjects.Count > 0 ? checked((uint)rawSharedOffset) : 0U);
        IReadOnlyList<SerializedObject> outlineObjects = serialized.OutlineObjects;
        long rawOutlineOffset = rawSharedOffset + serialized.SharedObjects.Sum(static item => item.Bytes.LongLength);
        if (plan.FirstPageOutlineCount > 0) {
            IReadOnlyList<SerializedObject> firstPage = serialized.PageGroups[0];
            outlineObjects = firstPage.Skip(firstPage.Count - plan.FirstPageOutlineCount).ToList();
            rawOutlineOffset = rawFirstPageOffset + pageLengths[0] - outlineObjects.Sum(static item => item.Bytes.LongLength);
        }
        byte[] outlineTable = BuildOutlineHintTable(outlineObjects, rawOutlineOffset);
        return new PageHintData(pageOffsetTable, sharedObjectTable, outlineTable);
    }

    // The generic hint table: where the bookmark objects start, how many there are and how long they are together.
    private static byte[] BuildOutlineHintTable(IReadOnlyList<SerializedObject> outlineObjects, long rawOffset) {
        if (outlineObjects.Count == 0) return Array.Empty<byte>();
        var writer = new PdfLinearizationBitWriter();
        writer.Write(checked((uint)outlineObjects[0].ObjectId), 32);
        writer.Write(checked((uint)rawOffset), 32);
        writer.Write(checked((uint)outlineObjects.Count), 32);
        writer.Write(checked((uint)outlineObjects.Sum(static item => item.Bytes.LongLength)), 32);
        return writer.ToArray();
    }

    private static byte[] BuildPageOffsetHintTable(
        uint[] objectCounts,
        uint[] pageLengths,
        IReadOnlyList<uint>[] sharedIdentifiers,
        uint firstPageOffset) {
        uint minObjects = objectCounts.Min();
        uint minPageLength = pageLengths.Min();
        int objectDeltaBits = BitsRequired(objectCounts.Max() - minObjects);
        int pageLengthDeltaBits = BitsRequired(pageLengths.Max() - minPageLength);
        int sharedCountBits = BitsRequired(checked((uint)sharedIdentifiers.Max(static identifiers => identifiers.Count)));
        uint maxSharedIdentifier = sharedIdentifiers.SelectMany(static identifiers => identifiers).DefaultIfEmpty(0U).Max();
        int sharedIdentifierBits = sharedIdentifiers.Any(static identifiers => identifiers.Count > 0) ? BitsRequired(maxSharedIdentifier) : 0;

        var writer = new PdfLinearizationBitWriter();
        writer.Write(minObjects, 32);
        writer.Write(firstPageOffset, 32);
        writer.Write((uint)objectDeltaBits, 16);
        writer.Write(minPageLength, 32);
        writer.Write((uint)pageLengthDeltaBits, 16);
        writer.Write(0U, 32);
        writer.Write(0U, 16);
        writer.Write(minPageLength, 32);
        writer.Write((uint)pageLengthDeltaBits, 16);
        writer.Write((uint)sharedCountBits, 16);
        writer.Write((uint)sharedIdentifierBits, 16);
        writer.Write(0U, 16);
        writer.Write(4U, 16);

        for (int index = 0; index < objectCounts.Length; index++) writer.Write(objectCounts[index] - minObjects, objectDeltaBits);
        writer.AlignToByte();
        for (int index = 0; index < pageLengths.Length; index++) writer.Write(pageLengths[index] - minPageLength, pageLengthDeltaBits);
        writer.AlignToByte();
        for (int index = 0; index < sharedIdentifiers.Length; index++) writer.Write(checked((uint)sharedIdentifiers[index].Count), sharedCountBits);
        writer.AlignToByte();
        for (int index = 1; index < sharedIdentifiers.Length; index++) {
            foreach (uint identifier in sharedIdentifiers[index]) writer.Write(identifier, sharedIdentifierBits);
        }
        writer.AlignToByte();
        for (int index = 0; index < objectCounts.Length; index++) writer.Write(0U, 0);
        writer.AlignToByte();
        for (int index = 0; index < objectCounts.Length; index++) writer.Write(0U, 0);
        writer.AlignToByte();
        for (int index = 0; index < pageLengths.Length; index++) writer.Write(pageLengths[index] - minPageLength, pageLengthDeltaBits);
        writer.AlignToByte();
        return writer.ToArray();
    }

    private static byte[] BuildSharedObjectHintTable(
        List<uint> groupLengths,
        uint firstPageEntryCount,
        uint firstSharedObjectNumber,
        uint firstSharedOffset) {
        if (groupLengths.Count == 0) throw new InvalidOperationException("Linearized PDF first-page group cannot be empty.");
        uint minLength = groupLengths.Min();
        int lengthDeltaBits = BitsRequired(groupLengths.Max() - minLength);
        var writer = new PdfLinearizationBitWriter();
        writer.Write(firstSharedObjectNumber, 32);
        writer.Write(firstSharedOffset, 32);
        writer.Write(firstPageEntryCount, 32);
        writer.Write(checked((uint)groupLengths.Count), 32);
        writer.Write(0U, 16);
        writer.Write(minLength, 32);
        writer.Write((uint)lengthDeltaBits, 16);
        foreach (uint length in groupLengths) writer.Write(length - minLength, lengthDeltaBits);
        writer.AlignToByte();
        foreach (uint _ in groupLengths) writer.Write(0U, 1);
        writer.AlignToByte();
        writer.AlignToByte();
        writer.AlignToByte();
        return writer.ToArray();
    }

    private static byte[] BuildLinearizationDictionary(
        int objectId,
        long fileLength,
        long hintOffset,
        long hintLength,
        int firstPageObjectId,
        long firstPageEnd,
        int pageCount,
        long mainXrefFirstEntryOffset) {
        string body = "<< /Linearized 1 /L " + Fixed(fileLength) +
            " /H [ " + Fixed(hintOffset) + " " + Fixed(hintLength) + " ] /O " + firstPageObjectId.ToString(CultureInfo.InvariantCulture) +
            " /E " + Fixed(firstPageEnd) + " /N " + pageCount.ToString(CultureInfo.InvariantCulture) +
            " /T " + Fixed(mainXrefFirstEntryOffset) + " >>\n";
        byte[] result = PdfObjectBytes.WrapIndirectObject(objectId, body);
        if (result.Length > 1024) throw new InvalidOperationException("Linearization parameter dictionary exceeds the first 1024 bytes of the PDF file.");
        return result;
    }

    private static byte[] BuildFirstPageXref(
        int firstGroupStart,
        int firstGroupCount,
        Dictionary<int, long> offsets,
        int totalSize,
        long mainXrefOffset,
        int catalogObjectId,
        int infoObjectId,
        string trailerIdEntry) {
        var builder = new StringBuilder();
        builder.Append("xref\n").Append(firstGroupStart.ToString(CultureInfo.InvariantCulture)).Append(' ')
            .Append(firstGroupCount.ToString(CultureInfo.InvariantCulture)).Append('\n');
        for (int objectId = firstGroupStart; objectId < firstGroupStart + firstGroupCount; objectId++) {
            offsets.TryGetValue(objectId, out long offset);
            AppendXrefEntry(builder, offset, inUse: true);
        }

        builder.Append("trailer\n<< /Size ").Append(totalSize.ToString(CultureInfo.InvariantCulture))
            .Append(" /Prev ").Append(Fixed(mainXrefOffset))
            .Append(" /Root ").Append(PdfSyntaxEscaper.IndirectReference(catalogObjectId));
        if (infoObjectId > 0) builder.Append(" /Info ").Append(PdfSyntaxEscaper.IndirectReference(infoObjectId));
        builder.Append(trailerIdEntry)
            .Append(" >>\nstartxref\n0\n%%EOF\n");
        return PdfEncoding.Latin1GetBytes(builder.ToString());
    }

    private static byte[] BuildMainXref(int firstGroupStart, Dictionary<int, long> offsets, long firstXrefOffset, string trailerIdEntry) {
        var builder = new StringBuilder();
        builder.Append("xref\n0 ").Append(firstGroupStart.ToString(CultureInfo.InvariantCulture)).Append('\n');
        AppendXrefEntry(builder, 0, inUse: false);
        for (int objectId = 1; objectId < firstGroupStart; objectId++) {
            if (!offsets.TryGetValue(objectId, out long offset)) throw new InvalidOperationException("Linearized PDF main xref is missing object " + objectId.ToString(CultureInfo.InvariantCulture) + ".");
            AppendXrefEntry(builder, offset, inUse: true);
        }
        builder.Append("trailer\n<< /Size ").Append(firstGroupStart.ToString(CultureInfo.InvariantCulture))
            .Append(trailerIdEntry)
            .Append(" >>\nstartxref\n").Append(firstXrefOffset.ToString(CultureInfo.InvariantCulture)).Append("\n%%EOF\n");
        return PdfEncoding.Latin1GetBytes(builder.ToString());
    }

    private static void AppendXrefEntry(StringBuilder builder, long offset, bool inUse) {
        if (offset < 0 || offset > 9999999999L) throw new NotSupportedException("Classic PDF cross-reference offsets cannot exceed ten decimal digits.");
        builder.Append(offset.ToString("0000000000", CultureInfo.InvariantCulture))
            .Append(inUse ? " 00000 n \n" : " 65535 f \n");
    }

    private static void RecordOffsets(IReadOnlyList<SerializedObject> objects, Dictionary<int, long> offsets, ref long position) {
        foreach (SerializedObject item in objects) {
            offsets[item.ObjectId] = position;
            position += item.Bytes.LongLength;
        }
    }

    private static void WriteGroup(Stream destination, IReadOnlyList<SerializedObject> objects, CancellationToken cancellationToken) {
        foreach (SerializedObject item in objects) {
            cancellationToken.ThrowIfCancellationRequested();
            Write(destination, item.Bytes);
        }
    }

    private static void Write(Stream destination, byte[] bytes) => destination.Write(bytes, 0, bytes.Length);

    #pragma warning disable CA1512 // ThrowIfNegative is unavailable on netstandard2.0 and net472.
    private static string Fixed(long value) {
        ArgumentOutOfRangeException.ThrowIfNegative(value);
        string text = value.ToString(CultureInfo.InvariantCulture);
        if (text.Length > FixedIntegerWidth) throw new NotSupportedException("Linearized PDF offset exceeds the supported fixed-width field.");
        return text.PadRight(FixedIntegerWidth, ' ');
    }
    #pragma warning restore CA1512

    private static int BitsRequired(uint value) {
        int bits = 0;
        while (value > 0U) {
            bits++;
            value >>= 1;
        }
        return bits;
    }

    private sealed class Numbering {
        internal Numbering(Dictionary<int, int> numberMap, int infoObjectId, int firstGroupStart, int linearizationObjectId, int catalogObjectId, int firstPageObjectId, int hintObjectId, int totalObjectCount) {
            NumberMap = numberMap;
            InfoObjectId = infoObjectId;
            FirstGroupStart = firstGroupStart;
            LinearizationObjectId = linearizationObjectId;
            CatalogObjectId = catalogObjectId;
            FirstPageObjectId = firstPageObjectId;
            HintObjectId = hintObjectId;
            TotalObjectCount = totalObjectCount;
        }
        internal Dictionary<int, int> NumberMap { get; }
        internal int InfoObjectId { get; }
        internal int FirstGroupStart { get; }
        internal int FirstGroupCount => TotalObjectCount - FirstGroupStart + 1;
        internal int LinearizationObjectId { get; }
        internal int CatalogObjectId { get; }
        internal int FirstPageObjectId { get; }
        internal int HintObjectId { get; }
        internal int TotalObjectCount { get; }
    }

    private sealed class SerializedObjects {
        internal SerializedObjects(IReadOnlyList<SerializedObject> documentObjects, IReadOnlyList<IReadOnlyList<SerializedObject>> pageGroups,
            IReadOnlyList<SerializedObject> sharedObjects, IReadOnlyList<SerializedObject> outlineObjects, IReadOnlyList<SerializedObject> remainingObjects) {
            DocumentObjects = documentObjects; OutlineObjects = outlineObjects; PageGroups = pageGroups; SharedObjects = sharedObjects; RemainingObjects = remainingObjects;
        }
        /// <summary>The catalog, then the other objects a viewer needs to open the document.</summary>
        internal IReadOnlyList<SerializedObject> DocumentObjects { get; }
        internal IReadOnlyList<SerializedObject> OutlineObjects { get; }
        internal IReadOnlyList<IReadOnlyList<SerializedObject>> PageGroups { get; }
        internal IReadOnlyList<SerializedObject> SharedObjects { get; }
        internal IReadOnlyList<SerializedObject> RemainingObjects { get; }
    }

    private readonly struct SerializedObject {
        internal SerializedObject(int objectId, int sourceId, byte[] bytes) { ObjectId = objectId; SourceId = sourceId; Bytes = bytes; }
        internal int ObjectId { get; }
        internal int SourceId { get; }
        internal byte[] Bytes { get; }
    }

    private readonly struct PageHintData {
        internal PageHintData(byte[] pageOffsetTable, byte[] sharedObjectTable, byte[] outlineTable) { PageOffsetTable = pageOffsetTable; SharedObjectTable = sharedObjectTable; OutlineTable = outlineTable; }
        internal byte[] PageOffsetTable { get; }
        internal byte[] SharedObjectTable { get; }
        internal byte[] OutlineTable { get; }
    }
}
