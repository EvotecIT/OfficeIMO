using System.Text;
using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

/// <summary>RRIP records for one ISO directory record. Fragmented names and links are decoded after assembly.</summary>
internal sealed class Iso9660RockRidge {
    internal string? Name { get; private set; }
    internal string? Link { get; private set; }
    internal uint? Mode { get; private set; }
    internal uint? Links { get; private set; }
    internal uint User { get; private set; }
    internal uint Group { get; private set; }
    internal uint Serial { get; private set; }
    internal ulong? Device { get; private set; }
    internal uint? Child { get; private set; }
    internal uint? Parent { get; private set; }
    internal bool Relocated { get; private set; }
    internal bool Compressed { get; private set; }
    internal bool Sparse { get; private set; }
    private DateTimeOffset?[]? _times;
    private int _timeFlags;
    private List<byte>? _name;
    private bool _nameContinues;
    private List<byte>? _component;
    private StringBuilder? _link;
    private bool _linkContinues;
    private bool _componentContinues;

    internal DateTimeOffset? Time(int index) => _times?[index];

    internal void Read(ReadOnlySpan<byte> field, long offset, int pathLimit, string identifier) {
        ushort signature = Iso9660Susp.Signature(field);
        if (signature is not (0x5058 or 0x504E or 0x4E4D or 0x534C or 0x5446 or 0x434C or 0x504C or 0x5245 or 0x5A46 or 0x5346))
            return;
        if (field[3] != 1) throw Corrupt(offset + 3, "Rock Ridge entry version 1");
        switch (signature) {
            case 0x5058: // PX (the older RRIP entry omits the serial)
                Require(field.Length is 36 or 44 && !Mode.HasValue, offset, "one complete Rock Ridge PX");
                Mode = Number(field, offset, 4);
                Links = Number(field, offset, 12);
                User = Number(field, offset, 20);
                Group = Number(field, offset, 28);
                if (field.Length == 44) Serial = Number(field, offset, 36);
                break;
            case 0x504E: // PN
                Require(field.Length == 20 && !Device.HasValue, offset, "one complete Rock Ridge PN");
                Device = ((ulong)Number(field, offset, 4) << 32) | Number(field, offset, 12);
                break;
            case 0x4E4D: ReadName(field, offset, pathLimit, identifier); break; // NM
            case 0x534C: ReadLink(field, offset, pathLimit); break; // SL
            case 0x5446: ReadTimes(field, offset); break; // TF
            case 0x434C: // CL
                Require(field.Length == 12 && !Child.HasValue, offset, "one complete Rock Ridge CL");
                Child = Number(field, offset, 4);
                break;
            case 0x504C: // PL
                Require(field.Length == 12 && !Parent.HasValue, offset, "one complete Rock Ridge PL");
                Parent = Number(field, offset, 4);
                break;
            case 0x5245: // RE
                Require(field.Length == 4 && !Relocated, offset, "one complete Rock Ridge RE");
                Relocated = true;
                break;
            case 0x5A46: Compressed = true; break; // ZF
            case 0x5346: Sparse = true; break; // SF
        }
    }

    private void ReadName(ReadOnlySpan<byte> field, long offset, int pathLimit, string identifier) {
        Require(field.Length >= 5 && (_name == null || _nameContinues) && Name == null, offset, "a Rock Ridge NM entry");
        byte flags = field[4];
        if (flags is 2 or 4) {
            string special = flags == 2 ? "." : "..";
            Require(field.Length == 5 && _name == null && identifier == special, offset, "an NM flag matching the dot record");
            Name = special;
            return;
        }
        Require(flags <= 1 && field.Length > 5, offset, "Rock Ridge NM name bytes and continuation flag");
        _name ??= new List<byte>();
        AppendBytes(_name, field.Slice(5), pathLimit);
        _nameContinues = flags == 1;
    }

    private void ReadLink(ReadOnlySpan<byte> field, long offset, int pathLimit) {
        Require(field.Length >= 7 && field[4] <= 1 && (_link == null || _linkContinues), offset, "a Rock Ridge SL entry");
        _link ??= new StringBuilder();
        _linkContinues = field[4] == 1;
        for (int i = 5; i < field.Length;) {
            Require(field.Length - i >= 2, offset + i, "a Rock Ridge SL component header");
            byte flags = field[i];
            int length = field[i + 1];
            Require(length <= field.Length - i - 2, offset + i + 1, "a complete Rock Ridge SL component");
            if (flags <= 1) {
                Require(length > 0, offset + i, "a nonempty Rock Ridge SL text component");
                _component ??= new List<byte>();
                AppendBytes(_component, field.Slice(i + 2, length), pathLimit);
                _componentContinues = flags == 1;
                if (!_componentContinues) {
                    string component = Decode(_component, offset + i + 2);
                    Require(component.IndexOf('/') < 0, offset + i, "one Rock Ridge SL path component");
                    AppendComponent(component, pathLimit);
                    _component.Clear();
                }
            } else {
                Require(!_componentContinues && length == 0 && flags is 2 or 4 or 8, offset + i,
                    "Rock Ridge SL current, parent or root flags");
                if (flags == 8) {
                    Require(_link.Length == 0, offset + i, "a root component at the start of the SL target");
                    _link.Append('/');
                } else AppendComponent(flags == 2 ? "." : "..", pathLimit);
            }
            i += 2 + length;
        }
    }

    private void AppendComponent(string component, int pathLimit) {
        if (_link!.Length != 0 && _link[_link.Length - 1] != '/') _link.Append('/');
        ArchiveLimits.Check(_link.Length + (long)component.Length, pathLimit, nameof(ArchiveInspectionOptions.MaxPathLength));
        _link.Append(component);
    }

    private static void AppendBytes(List<byte> bytes, ReadOnlySpan<byte> fragment, int pathLimit) {
        ArchiveLimits.Check(bytes.Count + (long)fragment.Length, 4L * pathLimit, nameof(ArchiveInspectionOptions.MaxPathLength));
        foreach (byte value in fragment) bytes.Add(value);
    }

    private void ReadTimes(ReadOnlySpan<byte> field, long offset) {
        Require(field.Length >= 5, offset, "a Rock Ridge TF header");
        int flags = field[4] & 127;
        int width = (field[4] & 128) != 0 ? 17 : 7;
        Require((_timeFlags & flags) == 0, offset, "one Rock Ridge TF value per timestamp");
        _timeFlags |= flags;
        _times ??= new DateTimeOffset?[7];
        int start = 5;
        for (int bit = 0; bit < 7; bit++) {
            if ((flags & (1 << bit)) == 0) continue;
            Require(field.Length - start >= width, offset + start, "a complete Rock Ridge TF timestamp");
            _times[bit] = ReadTime(field.Slice(start, width), offset + start, width == 17);
            start += width;
        }
        Require(start == field.Length, offset + start, "a Rock Ridge TF length matching its flags");
    }

    internal void Complete(long offset, int pathLimit) {
        Require(!_nameContinues && !_linkContinues && !_componentContinues, offset, "completed Rock Ridge NM and SL fragments");
        if (_name != null) {
            Name = Decode(_name, offset);
            Require(Name is not ("." or "..") && Name.IndexOf('/') < 0, offset, "one Rock Ridge NM path component");
            ArchiveLimits.Check(Name.Length, pathLimit, nameof(ArchiveInspectionOptions.MaxPathLength));
        }
        if (_link != null) Link = _link.ToString();
    }

    private static string Decode(List<byte> bytes, long offset) {
        Require(!bytes.Contains(0), offset, "Rock Ridge text without a NUL");
        try { return RockRidgeEncoding.GetString(bytes.ToArray()); }
        catch (DecoderFallbackException error) { throw new ArchiveCorruptionException(FormatName, offset, "UTF-8 Rock Ridge text", error); }
    }

    private static uint Number(ReadOnlySpan<byte> field, long offset, int start) => Both32(field.Slice(start), offset + start);

    private static void Require(bool condition, long offset, string expected) {
        if (!condition) throw Corrupt(offset, expected);
    }
}
