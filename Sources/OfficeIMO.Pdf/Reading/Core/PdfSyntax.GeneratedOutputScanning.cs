namespace OfficeIMO.Pdf;

internal readonly struct PdfStructuralMarkerCounts {
    internal PdfStructuralMarkerCounts(int indirectObjectHeaders, int startXrefMarkers, int maximumObjectCharacters, int maximumRawStreamBytes, int objectStreamMembers) {
        IndirectObjectHeaders = indirectObjectHeaders;
        StartXrefMarkers = startXrefMarkers;
        MaximumObjectCharacters = maximumObjectCharacters;
        MaximumRawStreamBytes = maximumRawStreamBytes;
        ObjectStreamMembers = objectStreamMembers;
    }

    internal int IndirectObjectHeaders { get; }
    internal int StartXrefMarkers { get; }
    internal int MaximumObjectCharacters { get; }
    internal int MaximumRawStreamBytes { get; }
    /// <summary>The objects that object streams declare. They have no header of their own.</summary>
    internal int ObjectStreamMembers { get; }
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
        int objectStreamMembers = 0;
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
            if (rawStreamBytes > 0) objectStreamMembers = (int)Math.Min(int.MaxValue, (long)objectStreamMembers + ReadObjectStreamMemberCount(text, bodyStart, bodyEnd - rawStreamBytes));
            objectCursor = objectEnd;
        }

        int startXrefMarkers = 0;
        int startXrefCursor = 0;
        while (TryReadNextStartXrefOffset(text, ref startXrefCursor, out _)) {
            startXrefMarkers = checked(startXrefMarkers + 1);
        }

        ThrowIfParsingTimeExceeded(parseTimer, limits);
        return new PdfStructuralMarkerCounts(count, startXrefMarkers, maximumObjectCharacters, maximumRawStreamBytes, objectStreamMembers);
    }

    // Reads /N from the dictionary of an object stream, and returns zero for any other stream.
    private static int ReadObjectStreamMemberCount(PdfByteContentText text, int start, int end) {
        bool isObjectStream = false;
        long members = 0L;
        for (int index = start; index < end - 3; index++) {
            if (text[index] != '/') continue;
            if (index < end - 6 && MatchesAt(text, index, "/ObjStm")) isObjectStream = true;
            else if (text[index + 1] == 'N' && text[index + 2] is (' ' or '\r' or '\n' or '\t')) {
                members = 0L;
                for (int digit = index + 3; digit < end && text[digit] is >= '0' and <= '9' && members < int.MaxValue; digit++) members = members * 10L + (text[digit] - '0');
            }
        }
        return isObjectStream ? (int)Math.Min(int.MaxValue, members) : 0;
    }

}
