namespace OfficeIMO.Pdf;

internal static partial class PdfSyntax {
    /// <summary>One cross-reference section of the active chain: a table, or a stream when <see cref="Stream"/> is set.</summary>
    private readonly struct XrefSection {
        internal XrefSection((int ObjectNumber, int Offset, int Generation, bool InUse)[] entries, int? hybridStreamOffset) {
            Entries = entries;
            HybridStreamOffset = hybridStreamOffset;
            StreamObjectNumber = 0;
            Stream = null;
        }

        internal XrefSection(int streamObjectNumber, PdfStream stream) {
            Entries = Array.Empty<(int ObjectNumber, int Offset, int Generation, bool InUse)>();
            HybridStreamOffset = null;
            StreamObjectNumber = streamObjectNumber;
            Stream = stream;
        }

        internal (int ObjectNumber, int Offset, int Generation, bool InUse)[] Entries { get; }
        internal int? HybridStreamOffset { get; }
        internal int StreamObjectNumber { get; }
        internal PdfStream? Stream { get; }
    }

    /// <summary>
    /// Follows the /Prev chain from the active section and returns its readable sections, oldest first. An update may
    /// continue a cross-reference stream with a table and the other way round. The chain is broken when a /Prev pointer
    /// after the active section leads to no readable section. A longer chain than the revision limit allows is refused.
    /// </summary>
    private static List<XrefSection> GetXrefChain(
        PdfByteContentText text,
        List<(int ObjectNumber, int Offset, PdfStream Stream)> xrefStreams,
        int activeXrefOffset,
        Dictionary<int, PdfIndirectObject> map,
        XrefObjectScanBudget scanBudget,
        PdfReadLimits limits,
        out bool broken,
        CancellationToken cancellationToken) {
        var byOffset = new Dictionary<int, (int ObjectNumber, PdfStream Stream)>();
        foreach (var xrefStream in xrefStreams) {
            cancellationToken.ThrowIfCancellationRequested();
            byOffset[xrefStream.Offset] = (xrefStream.ObjectNumber, xrefStream.Stream);
        }

        broken = false;
        var sections = new List<XrefSection>();
        var visited = new HashSet<int>();
        long formerStreamBytes = 0;
        int? offset = activeXrefOffset;
        while (offset.HasValue) {
            cancellationToken.ThrowIfCancellationRequested();
            int current = SkipXrefPadding(text, offset.Value);
            // A pointer back to a section already read adds nothing.
            if (!visited.Add(current)) break;
            ThrowIfXrefChainTooLong(sections.Count, limits);
            if (byOffset.TryGetValue(current, out var section)) {
                // A later section may free this object; following the chain again then finds the same stream.
                scanBudget.FormerXrefStreams[current] = new PdfIndirectObject(section.ObjectNumber, 0, section.Stream);
                sections.Add(new XrefSection(section.ObjectNumber, section.Stream));
                offset = GetPreviousXrefOffset(section.Stream.Dictionary);
            } else if (TryParseClassicXrefTable(text, current, out var entries, out int? previous, out _, out int? hybridStreamOffset, cancellationToken)) {
                sections.Add(new XrefSection(entries, hybridStreamOffset));
                offset = previous;
            } else if ((scanBudget.FormerXrefStreams.TryGetValue(current, out PdfIndirectObject? former) ||
                TryParseIndirectObjectAt(text, current, map, scanBudget, out former, cancellationToken)) &&
                former.Value is PdfStream formerStream && formerStream.Dictionary.Get<PdfName>("Type")?.Name == "XRef" &&
                // Real sections do not overlap, so together they never hold more data than the file.
                (formerStreamBytes += formerStream.DataLength) <= text.Length) {
                // A later update may free or replace the stream object; its section still belongs to the chain.
                // It is kept for the next time the chain is followed, so its data counts once against the limits.
                scanBudget.FormerXrefStreams[current] = former;
                sections.Add(new XrefSection(former.ObjectNumber, formerStream));
                offset = GetPreviousXrefOffset(formerStream.Dictionary);
            } else {
                broken = sections.Count > 0;
                break;
            }
            if (offset < 0) {
                broken = true;
                break;
            }
            // Some producers write /Prev 0 when there is no earlier section.
            if (offset == 0) break;
        }

        sections.Reverse();
        return sections;
    }

    private static void ThrowIfXrefChainTooLong(int sectionCount, PdfReadLimits limits) {
        if (sectionCount >= limits.MaxRevisions) {
            throw PdfReadLimit.Exceeded(nameof(limits.MaxRevisions), limits.MaxRevisions, (long)sectionCount + 1);
        }
    }

    /// <summary>
    /// Whether every section of the active chain can be read, so an update may continue it with /Prev.
    /// </summary>
    internal static bool HasIntactXrefChain(byte[] pdf, Dictionary<int, PdfIndirectObject> objects, CancellationToken cancellationToken) {
        var text = new PdfByteContentText(pdf);
        if (!TryGetLatestStartXrefOffset(text, out int activeXrefOffset, cancellationToken)) return false;
        using ClassicXrefSectionMemo xrefSections = ClassicXrefSectionMemo.Enter(text);
        // The file was already read within its caller's limits.
        var limits = new PdfReadLimits { MaxRevisions = int.MaxValue, MaxInputBytes = long.MaxValue };
        List<XrefSection> sections = GetXrefChain(text, new List<(int ObjectNumber, int Offset, PdfStream Stream)>(), activeXrefOffset, objects,
            new XrefObjectScanBudget(limits), limits, out bool broken, cancellationToken);
        return sections.Count > 0 && !broken;
    }

    /// <summary>Whether the indirect object with this number and generation starts at an offset of the file.</summary>
    internal static bool IsIndirectObjectAt(byte[] pdf, int offset, int objectNumber, int generation, CancellationToken cancellationToken) =>
        TryReadIndirectObjectHeaderAt(new PdfByteContentText(pdf), offset, pdf.Length, out IndirectObjectHeader header, cancellationToken: cancellationToken) &&
        header.ObjectNumber == objectNumber && header.Generation == generation;

    /// <summary>The /Prev offset, null when there is none, or -1 when its value cannot be an offset.</summary>
    private static int? GetPreviousXrefOffset(PdfDictionary dictionary) =>
        !dictionary.Items.TryGetValue("Prev", out PdfObject? value) || value is PdfNull ? null
            : value is PdfNumber { Value: >= 0 and <= int.MaxValue } previous ? (int)Math.Floor(previous.Value) : -1;

    /// <summary>Some producers point a few bytes early, into the white space before the section.</summary>
    private static int SkipXrefPadding(PdfByteContentText text, int offset) {
        const int maximumPadding = 1024;
        int limit = (int)Math.Min(text.Length, (long)offset + maximumPadding);
        int position = offset;
        while (position >= 0 && position < limit && char.IsWhiteSpace(text[position])) position++;
        return position >= 0 && position < limit ? position : offset;
    }

    /// <summary>
    /// When the active cross-reference chain breaks off, returns the objects its readable sections describe.
    /// The rest can only be found by scanning. Returns <see langword="null"/> for a complete chain.
    /// </summary>
    private static HashSet<int>? GetObjectsOfBrokenXrefChain(
        Dictionary<int, PdfIndirectObject> map,
        PdfByteContentText text,
        Dictionary<int, int> parsedOffsets,
        XrefObjectScanBudget scanBudget,
        PdfReadLimits limits,
        PdfDecodedStreamBudget decodedStreamBudget,
        CancellationToken cancellationToken) {
        if (!TryGetLatestStartXrefOffset(text, out int activeXrefOffset, cancellationToken)) return null;
        var xrefStreams = new List<(int ObjectNumber, int Offset, PdfStream Stream)>();
        foreach (PdfIndirectObject entry in map.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!IsUnbuiltWithOtherType(entry, "XRef") && entry.Value is PdfStream stream &&
                stream.Dictionary.Get<PdfName>("Type")?.Name == "XRef" &&
                parsedOffsets.TryGetValue(entry.ObjectNumber, out int offset)) {
                xrefStreams.Add((entry.ObjectNumber, offset, stream));
            }
        }

        List<XrefSection> sections = GetXrefChain(text, xrefStreams, activeXrefOffset, map, scanBudget, limits, out bool broken, cancellationToken);
        if (!broken) return null;
        var objects = new HashSet<int>();
        void AddStreamEntries(PdfStream stream) {
            byte[] data = decodedStreamBudget.Decode(stream, map, int.MaxValue, cancellationToken);
            foreach (XrefStreamEntry entry in ReadXrefStreamEntries(stream.Dictionary, data, static () => { }, cancellationToken)) objects.Add(entry.ObjectNumber);
        }
        foreach (XrefSection section in sections) {
            cancellationToken.ThrowIfCancellationRequested();
            if (section.Stream is not null) AddStreamEntries(section.Stream);
            foreach (var entry in section.Entries) objects.Add(entry.ObjectNumber);
            foreach (var hybrid in xrefStreams) {
                if (hybrid.Offset == section.HybridStreamOffset) AddStreamEntries(hybrid.Stream);
            }
        }
        return objects;
    }
}
