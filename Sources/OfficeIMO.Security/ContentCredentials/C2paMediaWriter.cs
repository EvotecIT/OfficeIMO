using System.Text;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>
/// Adds a credential to a HEIC, AVIF or MP4 file. The box goes behind the file type, so everything behind it moves and the tables
/// that hold file positions are corrected. Picture, sound and video data is copied as a stream.
/// </summary>
internal sealed class C2paMediaWriter {
    private const int MaximumBoxes = 1_000_000;
    private readonly long _maximumTableBytes;
    private const int MaximumDepth = 16;
    private readonly Stream _input;
    private readonly CancellationToken _cancellationToken;
    private readonly List<OfficeIsoMediaBox> _root;
    /// <summary>The credentials that are replaced, in order, and how many bytes each one and those before it take.</summary>
    private readonly List<long> _removedStarts = new(), _removedEnds = new(), _removedBytes = new();
    private readonly List<(long Offset, byte[] Content)> _changes = new();
    private long _added, _tableBytes;
    private int _boxes;

    internal C2paMediaWriter(Stream input, long maximumTableBytes, CancellationToken cancellationToken) {
        _maximumTableBytes = Math.Min(64L * 1024 * 1024, maximumTableBytes);
        _input = input;
        _cancellationToken = cancellationToken;
        _root = ReadBoxes(0, input.Length);
        if (_root[0].Type != "ftyp" || _root.Count(box => box.Type == "ftyp") != 1) throw new InvalidDataException("The media file does not start with its type.");
        if (_root.Any(box => box.Type is "moof" or "sidx" or "styp" or "mfra")) throw new NotSupportedException("Videos in fragments cannot be signed yet.");
        long removed = 0;
        foreach (OfficeIsoMediaBox box in _root) {
            if (!OfficeProvenanceIsoMedia.IsCredential(input, box, cancellationToken)) continue;
            _removedStarts.Add(box.Offset);
            _removedEnds.Add(box.EndOffset);
            _removedBytes.Add(removed += box.EndOffset - box.Offset);
        }
    }

    /// <summary>Writes the file with an empty credential and returns where the credential starts.</summary>
    internal long Write(Stream output, int storeLength) {
        byte[] lead = C2paManifestWriter.Join(OfficeProvenanceIsoMedia.C2paUserType, new byte[4], Encoding.ASCII.GetBytes("manifest\0"), new byte[8]);
        byte[] box = C2paManifestWriter.Box("uuid", lead, new byte[storeLength]);
        _added = box.Length;
        _changes.Clear();
        _tableBytes = 0;
        _boxes = 0;
        foreach (OfficeIsoMediaBox item in _root) Visit(item, depth: 0);

        Copy(output, _root[0]);
        long start = output.Position + 8 + lead.Length;
        output.Write(box, 0, box.Length);
        foreach (OfficeIsoMediaBox item in _root.Skip(1)) if (!IsRemoved(item)) Copy(output, item);
        foreach ((long offset, byte[] content) in _changes) {
            output.Position = Move(offset);
            output.Write(content, 0, content.Length);
        }
        return start;
    }

    private bool IsRemoved(OfficeIsoMediaBox box) => _removedStarts.BinarySearch(box.Offset) >= 0;

    /// <summary>The new position of a byte.</summary>
    private long Move(long offset) {
        if (offset < _root[0].EndOffset) return offset;
        _cancellationToken.ThrowIfCancellationRequested();
        int index = _removedStarts.BinarySearch(offset);
        if (index < 0) index = ~index - 1; // The last credential that starts before the byte.
        if (index < 0) return offset + _added;
        if (offset < _removedEnds[index]) throw new InvalidDataException("The media file uses its credential as content.");
        return offset + _added - _removedBytes[index];
    }

    private void Visit(OfficeIsoMediaBox box, int depth) {
        if (depth > MaximumDepth) throw new C2paLimitException("The boxes of this media file are nested deeper than the signer reads.");
        switch (box.Type) {
            case "moov" or "trak" or "mdia" or "minf" or "stbl" or "dinf" or "meta":
                foreach (OfficeIsoMediaBox child in Children(box)) Visit(child, depth + 1);
                break;
            case "stco": MoveTable(box, 4); break;
            case "co64": MoveTable(box, 8); break;
            case "iloc": MoveItems(box); break;
            case "dref":
                foreach (OfficeIsoMediaBox reference in ReadBoxes(box.DataOffset + 8, box.EndOffset)) {
                    byte[] header = ReadContent(reference, 4);
                    if ((header[3] & 1) == 0) throw new NotSupportedException("Media files that keep their content in other files cannot be signed.");
                }
                break;
            case "cmov": throw new NotSupportedException("Media files with a compressed header cannot be signed.");
            case "saio": throw new NotSupportedException("Encrypted media files cannot be signed.");
        }
    }

    private List<OfficeIsoMediaBox> Children(OfficeIsoMediaBox box) =>
        ReadBoxes(OfficeProvenanceIsoMedia.GetChildOffset(_input, box, _cancellationToken), box.EndOffset);

    private List<OfficeIsoMediaBox> ReadBoxes(long start, long end) {
        List<OfficeIsoMediaBox> boxes = OfficeProvenanceIsoMedia.ReadBoxes(_input, start, end, MaximumBoxes - _boxes, _cancellationToken);
        _boxes += boxes.Count;
        return boxes;
    }

    private byte[] ReadContent(OfficeIsoMediaBox box, int minimum) {
        long length = box.EndOffset - box.DataOffset;
        if (length < minimum) throw new InvalidDataException("The media file contains a truncated box.");
        if ((_tableBytes += length) > _maximumTableBytes) throw new C2paLimitException("The tables of this media file are larger than the signer reads.");
        return OfficeProvenanceIsoMedia.Read(_input, box.DataOffset, (int)length, _cancellationToken);
    }

    private void MoveTable(OfficeIsoMediaBox box, int size) {
        byte[] table = ReadContent(box, 8);
        long count = OfficeProvenanceBinary.ReadUInt32(table, 4, littleEndian: false);
        if (count * size > table.Length - 8) throw new InvalidDataException("The media file contains a truncated table.");
        for (int offset = 8; count > 0; count--, offset += size) WriteNumber(table, offset, size, Move(ReadNumber(table, offset, size)));
        _changes.Add((box.DataOffset, table));
    }

    /// <summary>Corrects the places of pictures and metadata, which consist of a base and the parts relative to it.</summary>
    private void MoveItems(OfficeIsoMediaBox box) {
        byte[] table = ReadContent(box, 8);
        int version = table[0], cursor = 6;
        int offsetSize = table[4] >> 4, lengthSize = table[4] & 15, baseSize = table[5] >> 4, indexSize = version == 0 ? 0 : table[5] & 15;
        if (version > 2 || new[] { offsetSize, lengthSize, baseSize, indexSize }.Any(size => size is not (0 or 4 or 8))) {
            throw new NotSupportedException("The places of the pictures in this file are written in a way the signer does not support.");
        }
        int Take(int size) {
            _cancellationToken.ThrowIfCancellationRequested();
            if (size > table.Length - cursor) throw new InvalidDataException("The media file contains a truncated table.");
            cursor += size;
            return cursor - size;
        }
        int wide = version == 2 ? 4 : 2;
        for (long count = ReadNumber(table, Take(wide), wide); count > 0; count--) {
            Take(wide); // Number of the item.
            int method = version == 0 ? 0 : (int)ReadNumber(table, Take(2), 2) & 15;
            long source = ReadNumber(table, Take(2), 2);
            int start = Take(baseSize);
            long origin = ReadNumber(table, start, baseSize);
            var parts = new List<int>();
            for (long extents = ReadNumber(table, Take(2), 2); extents > 0; extents--) {
                Take(indexSize);
                parts.Add(Take(offsetSize));
                Take(lengthSize);
            }
            if (method != 0 || parts.Count == 0) continue; // Relative to another item or box, which moves with it.
            if (source != 0) throw new NotSupportedException("Media files that keep their content in other files cannot be signed.");
            List<long> moves = parts.Select(part => origin + ReadNumber(table, part, offsetSize)).Select(position => Move(position) - position).Distinct().ToList();
            if (moves.Count == 1 && baseSize > 0 && origin + moves[0] >= 0) WriteNumber(table, start, baseSize, origin + moves[0]);
            else if (offsetSize > 0) foreach (int part in parts) WriteNumber(table, part, offsetSize, Move(origin + ReadNumber(table, part, offsetSize)) - origin);
            else throw new NotSupportedException("The places of the pictures in this file are written in a way the signer does not support.");
        }
        _changes.Add((box.DataOffset, table));
    }

    private static long ReadNumber(byte[] data, int offset, int size) => size switch {
        0 => 0,
        2 => OfficeProvenanceBinary.ReadUInt16(data, offset, littleEndian: false),
        4 => OfficeProvenanceBinary.ReadUInt32(data, offset, littleEndian: false),
        _ => OfficeProvenanceBinary.ReadUInt64(data, offset, littleEndian: false) is ulong value and <= long.MaxValue / 2 ? (long)value : throw new InvalidDataException("The media file contains an invalid position.")
    };

    private static void WriteNumber(byte[] data, int offset, int size, long value) {
        if (value < 0) throw new NotSupportedException("The places of the content in this file are written in a way the signer does not support.");
        if (size == 4 && value > uint.MaxValue) throw new NotSupportedException("The media file has no room for positions beyond 4 GB, which the credential would need.");
        if (size == 4) OfficeProvenanceBinary.WriteUInt32(data, offset, (uint)value, littleEndian: false);
        else OfficeProvenanceBinary.WriteUInt64(data, offset, (ulong)value, littleEndian: false);
    }

    private void Copy(Stream output, OfficeIsoMediaBox box) {
        var buffer = new byte[256 * 1024];
        _input.Position = box.Offset;
        for (long rest = box.EndOffset - box.Offset; rest > 0;) {
            _cancellationToken.ThrowIfCancellationRequested();
            int count = (int)Math.Min(rest, buffer.Length);
            OfficeProvenanceBinary.ReadExactly(_input, buffer, 0, count);
            output.Write(buffer, 0, count);
            rest -= count;
        }
    }

    /// <summary>Describes the content binding. The boxes left out are those the specification requires.</summary>
    internal static object CreateBinding(byte[] hash) => C2paCborWriter.Map(
        ("exclusions", new object[] {
            C2paCborWriter.Map(("xpath", "/uuid"), ("data", new object[] { C2paCborWriter.Map(("offset", 8L), ("value", OfficeProvenanceIsoMedia.C2paUserType)) })),
            C2paCborWriter.Map(("xpath", "/ftyp")),
            C2paCborWriter.Map(("xpath", "/mfra"))
        }),
        ("alg", C2paManifestWriter.HashAlgorithm),
        ("hash", hash));
}
