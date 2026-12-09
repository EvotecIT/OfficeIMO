using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

/// <summary>IEEE P1281 framing, including the root extension registry and deferred continuation areas.</summary>
internal sealed class Iso9660Susp {
    private delegate void UseEntry(ReadOnlySpan<byte> field, long offset);
    private readonly Func<uint, uint, uint, long, (byte[] Bytes, long Offset)> _continuation;
    private readonly List<bool> _extensions = new();
    private readonly int _pathLimit;
    private int _skip;
    private bool _present;

    internal Iso9660Susp(int pathLimit, Func<uint, uint, uint, long, (byte[] Bytes, long Offset)> continuation) {
        _pathLimit = pathLimit;
        _continuation = continuation;
    }

    internal bool HasRockRidge => _extensions.Contains(true);
    internal static ushort Signature(ReadOnlySpan<byte> field) => (ushort)((field[0] << 8) | field[1]);

    internal void Discover(ReadOnlySpan<byte> field, long offset) {
        int start = IsSp(field) ? 0 : field.Length >= 16 && IsSp(field.Slice(14)) ? 14 : -1;
        if (start < 0) return;
        field = field.Slice(start);
        offset += start;
        if (field.Length < 7 || field[2] != 7 || field[3] != 1 || field[4] != 0xBE || field[5] != 0xEF)
            throw Corrupt(offset, "the seven-byte SUSP SP indicator");
        _present = true;
        _skip = field[6];
        Walk(field.Slice(7), offset + 7, (entry, position) => {
            if (Signature(entry) != 0x4552) return; // ER
            if (entry.Length < 8 || entry[3] != 1 || entry[4] == 0 || entry[6] == 0 ||
                entry.Length != 8 + entry[4] + entry[5] + entry[6] || _extensions.Count == 255)
                throw Corrupt(position, "a complete SUSP ER extension reference");
            string id = Name(entry.Slice(8, entry[4]), false, position + 8);
            _extensions.Add(entry[7] == 1 && id is ("IEEE_P1282" or "RRIP_1991A") ||
                entry[7] == 0 && id == "IEEE_P1282");
        });
    }

    internal Iso9660RockRidge? Read(ReadOnlySpan<byte> field, long offset, string identifier) {
        if (!_present || field.Length <= _skip) return null;
        Iso9660RockRidge? rr = null;
        bool selected = HasRockRidge;
        Walk(field.Slice(_skip), offset + _skip, (entry, position) => {
            if (Signature(entry) == 0x4553) { // ES
                if (entry.Length != 5 || entry[3] != 1 || entry[4] == 0 || entry[4] > _extensions.Count)
                    throw Corrupt(position, "a SUSP ES selector for a registered extension");
                selected = _extensions[entry[4] - 1];
            } else if (selected) {
                rr ??= new Iso9660RockRidge();
                rr.Read(entry, position, _pathLimit, identifier);
            }
        });
        rr?.Complete(offset, _pathLimit);
        return rr;
    }

    private static bool IsSp(ReadOnlySpan<byte> field) => field.Length >= 2 && Signature(field) == 0x5350;

    private void Walk(ReadOnlySpan<byte> area, long offset, UseEntry use) {
        while (true) {
            (uint Block, uint Skip, uint Length, long Offset)? next = null;
            while (area.Length >= 4) {
                if (area[0] == 0 && AllZero(area)) break;
                int length = area[2];
                if (length < 4 || length > area.Length) throw Corrupt(offset + 2, "a complete SUSP entry");
                ReadOnlySpan<byte> field = area.Slice(0, length);
                switch (Signature(field)) {
                    case 0x5354: // ST
                        if (length != 4 || field[3] != 1) throw Corrupt(offset, "the four-byte SUSP ST terminator");
                        break;
                    case 0x4345: // CE
                        if (length != 28 || field[3] != 1 || next.HasValue)
                            throw Corrupt(offset, "one complete SUSP CE pointer per area");
                        next = (Both32(field.Slice(4), offset + 4), Both32(field.Slice(12), offset + 12),
                            Both32(field.Slice(20), offset + 20), offset);
                        break;
                    case 0x5350: throw Corrupt(offset, "SP only at the start of the root dot record");
                    default: use(field, offset); break;
                }
                if (Signature(field) == 0x5354) break;
                area = area.Slice(length);
                offset += length;
            }
            if (!next.HasValue) return;
            var ce = next.Value;
            var continued = _continuation(ce.Block, ce.Skip, ce.Length, ce.Offset);
            area = continued.Bytes;
            offset = continued.Offset;
        }
    }
}
