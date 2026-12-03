using System.Globalization;
using static OfficeIMO.Mobi.PalmDatabase;

namespace OfficeIMO.Mobi;

internal sealed class Kf8Content {
    private readonly byte[] _text;
    private readonly (int Start, int Length)[] _flows;
    private readonly (int Part, int Insertion)[] _positions;
    private readonly (int Start, int End)[] _partRanges;

    /// <summary>Reads FDST boundaries before decoding so each producer's text-length convention can be checked.</summary>
    internal static (int Start, int Length)[] ReadFlowTable(PalmDatabase database, MobiHeader header) {
        int maximum = Math.Min(MobiHeader.MaximumExpandedText, header.TextRecords * header.RecordSize);
        if (header.FlowIndex is not { } flowRecord) return new (int, int)[] { (0, header.Length) };
        ReadOnlySpan<byte> flow = database.Record(header.Record + flowRecord);
        if (!HasSignature(flow, "FDST"))
            throw new InvalidDataException("The Kindle FDST flow record is malformed.");
        int tableOffset = Number(flow, 4);
        int count = Number(flow, 8);
        if (count != header.FlowCount || count is < 1 or > 256 ||
            tableOffset < 12 || tableOffset > flow.Length || count > (flow.Length - tableOffset) / 8)
            throw new InvalidDataException("The Kindle FDST flow count or table bounds are invalid.");
        var flows = new (int Start, int Length)[count];
        int previous = 0;
        for (int i = 0; i < count; i++) {
            int entry = tableOffset + i * 8;
            int start = Number(flow, entry), end = Number(flow, entry + 4);
            if (start != previous || end < start || end > maximum)
                throw new InvalidDataException("Kindle flow ranges must be ordered and contained in the decompressed text.");
            flows[i] = (start, end - start);
            previous = end;
        }
        // KindleGen declares the size of the first flow. Other writers include all flows.
        if (header.Length != flows[0].Length && header.Length != previous)
            throw new InvalidDataException("Kindle FDST ranges do not match the declared main or total text size.");
        return flows;
    }

    internal Kf8Content(PalmDatabase database, MobiHeader header, byte[] raw,
        (int Start, int Length)[] flows, CancellationToken token) {
        _text = raw;
        _flows = flows;

        if (header.SkeletonIndex is not { } skeletonRecord || header.FragmentIndex is not { } fragmentRecord)
            throw new NotSupportedException("The Kindle Format 8 book does not provide supported skeleton and fragment indexes.");

        var skeletons = new MobiIndex(database, header.Record + skeletonRecord, header.Encoding, token).Rows;
        var fragments = new MobiIndex(database, header.Record + fragmentRecord, header.Encoding, token).Rows;
        if (skeletons.Count is < 1 or > 1_000) throw new InvalidDataException("The Kindle skeleton count exceeds its bounds.");
        _positions = new (int, int)[fragments.Count];
        Parts = new byte[skeletons.Count][];
        _partRanges = new (int, int)[skeletons.Count];
        ReadOnlySpan<byte> markup = Flow(0);
        int fragment = 0;
        int previousEnd = 0;
        for (int i = 0; i < skeletons.Count; i++) {
            token.ThrowIfCancellationRequested();
            var skeleton = skeletons[i];
            int count = skeleton.Require(1);
            int start = skeleton.Require(6);
            int length = skeleton.Require(6, 1);
            if (count > fragments.Count - fragment || start < previousEnd)
                throw new InvalidDataException("Kindle skeletons overlap or reference unavailable fragments.");
            ReadOnlySpan<byte> template = Slice(markup, start, length);
            using var part = new MemoryStream();
            int consumed = 0;
            int fragmentBytes = 0;
            for (int j = 0; j < count; j++, fragment++) {
                token.ThrowIfCancellationRequested();
                var row = fragments[fragment];
                int file = row.Require(3);
                int offset = row.Require(6);
                int size = row.Require(6, 1);
                if (file != i || offset != fragmentBytes ||
                    !int.TryParse(row.Name, NumberStyles.None, CultureInfo.InvariantCulture, out int absoluteInsertion))
                    throw new InvalidDataException("A Kindle fragment does not match its skeleton or source range.");
                int insertion = absoluteInsertion - start;
                int split = insertion - fragmentBytes;
                if (split < consumed || split > template.Length)
                    throw new InvalidDataException("A Kindle fragment points outside its reconstructed skeleton.");
                byte[] before = template.Slice(consumed, split - consumed).ToArray();
                part.Write(before, 0, before.Length);
                byte[] bytes = Slice(markup, start + length + fragmentBytes, size).ToArray();
                part.Write(bytes, 0, bytes.Length);
                _positions[fragment] = (i, insertion);
                consumed = split;
                fragmentBytes += size;
            }
            byte[] rest = template.Slice(consumed).ToArray();
            part.Write(rest, 0, rest.Length);
            Parts[i] = part.ToArray();
            previousEnd = start + length + fragmentBytes;
            _partRanges[i] = (start, previousEnd);
        }
        if (fragment != fragments.Count)
            throw new InvalidDataException("The Kindle fragment index contains unassigned fragments.");
    }

    internal byte[][] Parts { get; }
    internal int FlowCount => _flows.Length;

    internal ReadOnlySpan<byte> Flow(int index) {
        var (start, length) = _flows[index];
        return _text.AsSpan(start, length);
    }

    internal int? ResolveAbsolutePart(int offset) {
        int start = 0, end = _partRanges.Length - 1;
        while (start <= end) {
            int index = start + (end - start) / 2;
            var range = _partRanges[index];
            if (offset < range.Start) end = index - 1;
            else if (offset >= range.End) start = index + 1;
            else return index;
        }
        return null;
    }

    internal (int Part, int Offset)? Resolve(int fragment, int offset) {
        if (fragment < 0 || fragment >= _positions.Length || offset < 0) return null;
        var entry = _positions[fragment];
        return offset <= Parts[entry.Part].Length - entry.Insertion ? (entry.Part, entry.Insertion + offset) : null;
    }
}
