using System.Text;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>
/// Adds a credential to a HEIC, AVIF or MP4 file. The box goes behind the file type, so everything behind it moves and the tables
/// that hold file positions are corrected. Picture, sound and video data is copied as a stream.
/// </summary>
internal sealed class C2paMediaWriter {
    private const int MaximumBoxes = 1_000_000;
    private byte[] _tableBuffer = new byte[64 * 1024];
    private const int MaximumDepth = 16;
    private readonly Stream _input;
    private readonly CancellationToken _cancellationToken;
    private readonly List<OfficeIsoMediaBox> _root;
    /// <summary>The credentials that are replaced, in order, and how many bytes each one and those before it take.</summary>
    private readonly List<long> _removedStarts = new(), _removedEnds = new(), _removedBytes = new();
    private long _added;
    private int _boxes;

    internal C2paMediaWriter(Stream input, CancellationToken cancellationToken) {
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
        _boxes = 0;

        Copy(output, _root[0]);
        long start = output.Position + 8 + lead.Length;
        output.Write(box, 0, box.Length);
        foreach (OfficeIsoMediaBox item in _root.Skip(1)) if (!IsRemoved(item)) Copy(output, item);
        foreach (OfficeIsoMediaBox item in _root) Visit(item, output, depth: 0);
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

    private void Visit(OfficeIsoMediaBox box, Stream output, int depth) {
        if (depth > MaximumDepth) throw new C2paLimitException("The boxes of this media file are nested deeper than the signer reads.");
        switch (box.Type) {
            case "moov" or "trak" or "mdia" or "minf" or "stbl" or "dinf" or "meta":
                foreach (OfficeIsoMediaBox child in Children(box)) Visit(child, output, depth + 1);
                break;
            case "stco": MoveTable(box, output, 4); break;
            case "co64": MoveTable(box, output, 8); break;
            case "iloc": MoveItems(box, output); break;
            case "dref":
                foreach (OfficeIsoMediaBox reference in ReadBoxes(box.DataOffset + 8, box.EndOffset)) {
                    byte[] header = ReadTable(reference, reference.DataOffset, 4);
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

    // Only the current chunk or item is needed. The staged copy already contains any trailing data.
    private byte[] ReadTable(OfficeIsoMediaBox box, long position, int length) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (length > box.EndOffset - position) throw new InvalidDataException("The media file contains a truncated table.");
        if (_tableBuffer.Length < length) _tableBuffer = new byte[Math.Max(length, _tableBuffer.Length * 2)];
        _input.Position = position;
        OfficeProvenanceBinary.ReadExactly(_input, _tableBuffer, 0, length);
        return _tableBuffer;
    }

    private void MoveTable(OfficeIsoMediaBox box, Stream output, int size) {
        long count = ReadNumber(ReadTable(box, box.DataOffset, 8), 4, 4);
        long position = box.DataOffset + 8;
        if (count * size > box.EndOffset - position) throw new InvalidDataException("The media file contains a truncated table.");
        while (count > 0) {
            int length = (int)Math.Min(count * size, 64 * 1024);
            byte[] table = ReadTable(box, position, length);
            for (int offset = 0; offset < length; offset += size)
                WriteNumber(table, offset, size, Move(ReadNumber(table, offset, size)));
            output.Position = Move(position);
            output.Write(table, 0, length);
            count -= length / size;
            position += length;
        }
    }

    /// <summary>Corrects offsets one item at a time. Each item has a 16-bit extent count.</summary>
    private void MoveItems(OfficeIsoMediaBox box, Stream output) {
        byte[] header = ReadTable(box, box.DataOffset, 8);
        int version = header[0], wide = version == 2 ? 4 : 2;
        int offsetSize = header[4] >> 4, lengthSize = header[4] & 15, baseSize = header[5] >> 4, indexSize = version == 0 ? 0 : header[5] & 15;
        if (version > 2 || new[] { offsetSize, lengthSize, baseSize, indexSize }.Any(size => size is not (0 or 4 or 8)))
            throw new NotSupportedException("The places of the pictures in this file are written in a way the signer does not support.");
        long count = ReadNumber(ReadTable(box, box.DataOffset + 6, wide), 0, wide);
        long position = box.DataOffset + 6 + wide;
        int sourceAt = wide + (version == 0 ? 0 : 2), originAt = sourceAt + 2;
        int prefix = originAt + baseSize + 2, stride = indexSize + offsetSize + lengthSize;
        for (; count > 0; count--) {
            byte[] entry = ReadTable(box, position, prefix);
            int method = version == 0 ? 0 : (int)ReadNumber(entry, wide, 2) & 15;
            int extents = (int)ReadNumber(entry, prefix - 2, 2);
            int length = prefix + extents * stride;
            long start = position;
            position += length;
            if (position > box.EndOffset) throw new InvalidDataException("The media file contains a truncated table.");
            if (method != 0 || extents == 0) continue;
            if (ReadNumber(entry, sourceAt, 2) != 0) throw new NotSupportedException("Media files that keep their content in other files cannot be signed.");
            long origin = ReadNumber(entry, originAt, baseSize);
            entry = ReadTable(box, start, length);
            long? shift = null;
            bool same = true;
            for (int i = 0; i < (offsetSize == 0 ? 1 : extents); i++) {
                long address = origin + ReadNumber(entry, prefix + indexSize + i * stride, offsetSize);
                long delta = Move(address) - address;
                shift ??= delta;
                if (shift != delta) same = false;
            }
            if (same && baseSize > 0 && origin + shift >= 0)
                WriteNumber(entry, originAt, baseSize, origin + shift.GetValueOrDefault());
            else if (offsetSize > 0) {
                for (int i = 0; i < extents; i++) {
                    int offset = prefix + indexSize + i * stride;
                    WriteNumber(entry, offset, offsetSize, Move(origin + ReadNumber(entry, offset, offsetSize)) - origin);
                }
            } else throw new NotSupportedException("The places of the pictures in this file are written in a way the signer does not support.");
            output.Position = Move(start);
            output.Write(entry, 0, length);
        }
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
