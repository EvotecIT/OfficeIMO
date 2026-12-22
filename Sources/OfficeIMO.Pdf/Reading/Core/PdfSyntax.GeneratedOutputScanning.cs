namespace OfficeIMO.Pdf;

internal readonly struct PdfStructuralMarkerCounts {
    internal PdfStructuralMarkerCounts(int indirectObjectHeaders, int startXrefMarkers, int maximumObjectCharacters, int maximumRawStreamBytes, int objectStreams, int crossReferenceStreams, int objectStreamMembers) {
        IndirectObjectHeaders = indirectObjectHeaders;
        StartXrefMarkers = startXrefMarkers;
        MaximumObjectCharacters = maximumObjectCharacters;
        MaximumRawStreamBytes = maximumRawStreamBytes;
        ObjectStreams = objectStreams;
        CrossReferenceStreams = crossReferenceStreams;
        ObjectStreamMembers = objectStreamMembers;
    }

    internal int IndirectObjectHeaders { get; }
    internal int StartXrefMarkers { get; }
    internal int MaximumObjectCharacters { get; }
    internal int MaximumRawStreamBytes { get; }
    /// <summary>The objects that object streams declare. They have no header of their own.</summary>
    internal int ObjectStreamMembers { get; }
    internal int ObjectStreams { get; }
    internal int CrossReferenceStreams { get; }
    /// <summary>The objects that a reader finds: those with a header and those inside object streams.</summary>
    internal int IndirectObjects => (int)Math.Min(int.MaxValue, (long)IndirectObjectHeaders + ObjectStreamMembers);
    private long CrossReferenceStreamBytes => CrossReferenceStreams > 0 ? (IndirectObjects + 1L) * PdfXrefStreamTable.MaximumEntryBytes : 0L;
    /// <summary>The largest decoded object stream or cross-reference stream that this library writes.</summary>
    internal int MaximumStructureStreamBytes =>
        (int)Math.Min(int.MaxValue, Math.Max(ObjectStreams > 0 ? PdfObjectStreamPack.DecodedBytesAllowance : 0L, CrossReferenceStreamBytes));
    /// <summary>The decoded object streams and cross-reference streams together. They count as decoded streams, unlike the tables and objects they replace.</summary>
    internal long StructureStreamBytes =>
        (long)ObjectStreams * PdfObjectStreamPack.DecodedBytesAllowance + CrossReferenceStreams * CrossReferenceStreamBytes;

    /// <summary>What a reader needs beyond the source limits to open this output.</summary>
    internal PdfGeneratedOutputGrowth ToGrowth() => new(
        minimumRawStreamBytes: MaximumRawStreamBytes,
        minimumDecodedStreamBytes: MaximumStructureStreamBytes,
        additionalTotalDecodedStreamBytes: StructureStreamBytes,
        minimumObjectCharacters: MaximumObjectCharacters,
        minimumTokensPerObject: MaximumObjectCharacters);
}

internal static partial class PdfSyntax {
    internal static int CountIndirectObjectHeaders(byte[] pdf, PdfReadLimits limits) =>
        InspectStructuralMarkers(pdf, limits, measureObjects: false).IndirectObjectHeaders;

    internal static PdfStructuralMarkerCounts InspectStructuralMarkers(byte[] pdf, PdfReadLimits limits) =>
        InspectStructuralMarkers(pdf, limits, measureObjects: true);

    /// <summary>
    /// Counts only the indirect-object headers and startxref markers. A source document's counts are compared with its
    /// generated outputs; their object and stream sizes are not, so the object walk is skipped and they read zero.
    /// </summary>
    internal static PdfStructuralMarkerCounts CountSourceStructuralMarkers(ReadOnlyMemory<byte> pdf, PdfReadLimits limits) =>
        InspectStructuralMarkers(pdf, limits, measureObjects: false);

    private static PdfStructuralMarkerCounts InspectStructuralMarkers(ReadOnlyMemory<byte> pdf, PdfReadLimits limits, bool measureObjects) {
        Guard.NotNull(limits, nameof(limits));
        limits.Validate();
        var parseTimer = System.Diagnostics.Stopwatch.StartNew();
        var text = new PdfByteContentText(pdf);
        int count = 0;
        int maximumObjectCharacters = 0;
        int maximumRawStreamBytes = 0;
        int objectStreams = 0, crossReferenceStreams = 0, objectStreamMembers = 0;
        int cursor = 0;
        while (TryFindIndirectObjectHeader(
            text,
            cursor,
            text.Length,
            out IndirectObjectHeader header,
            parseTimer,
            limits)) {
            count = checked(count + 1);
            cursor = header.Index + header.Length;
        }

        int objectCursor = measureObjects ? 0 : text.Length;
        while (TryFindIndirectObjectHeader(
            text,
            objectCursor,
            text.Length,
            out IndirectObjectHeader header,
            parseTimer,
            limits)) {
            int bodyStart = header.Index + header.Length;
            int objectEnd = FindObjectEnd(text, bodyStart, out int rawStreamBytes);
            if (objectEnd < bodyStart) {
                objectCursor = bodyStart;
                continue;
            }

            int bodyEnd = objectEnd >= 6 &&
                MatchesAt(text, objectEnd - 6, "endobj")
                    ? objectEnd - 6
                    : objectEnd;
            maximumObjectCharacters = Math.Max(maximumObjectCharacters, Math.Max(0, bodyEnd - bodyStart));
            maximumRawStreamBytes = Math.Max(maximumRawStreamBytes, rawStreamBytes);
            if (rawStreamBytes > 0) CountStructureStream(text, bodyStart, bodyEnd - rawStreamBytes, ref objectStreams, ref crossReferenceStreams, ref objectStreamMembers);
            objectCursor = objectEnd;
        }

        int startXrefMarkers = 0;
        int startXrefCursor = 0;
        while (TryReadNextStartXrefOffset(text, ref startXrefCursor, out _)) {
            startXrefMarkers = checked(startXrefMarkers + 1);
        }

        ThrowIfParsingTimeExceeded(parseTimer, limits);
        // The scan sees members only in their compressed stream, and their limits apply to what they decode to.
        if (objectStreams > 0) maximumObjectCharacters = Math.Max(maximumObjectCharacters, PdfObjectStreamPack.MaximumMemberBytes);
        return new PdfStructuralMarkerCounts(count, startXrefMarkers, maximumObjectCharacters, maximumRawStreamBytes, objectStreams, crossReferenceStreams, objectStreamMembers);
    }

    // Object streams declare their member count as /N. Other streams are not counted.
    private static void CountStructureStream(PdfByteContentText text, int start, int end, ref int objectStreams, ref int crossReferenceStreams, ref int objectStreamMembers) {
        bool isObjectStream = false;
        long members = 0L;
        for (int index = start; index < end - 3; index++) {
            if (text[index] != '/') continue;
            if (index < end - 6 && MatchesAt(text, index, "/ObjStm")) isObjectStream = true;
            else if (index < end - 4 && MatchesAt(text, index, "/XRef")) { crossReferenceStreams++; return; }
            else if (text[index + 1] == 'N' && text[index + 2] is (' ' or '\r' or '\n' or '\t')) {
                members = 0L;
                for (int digit = index + 3; digit < end && text[digit] is >= '0' and <= '9' && members < int.MaxValue; digit++) members = members * 10L + (text[digit] - '0');
            }
        }
        if (!isObjectStream) return;
        objectStreams++;
        objectStreamMembers = (int)Math.Min(int.MaxValue, objectStreamMembers + members);
    }

}
