using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

/// <summary>One file section or directory reference as encoded on the image.</summary>
internal sealed class Iso9660DirectoryRecord {
    private Iso9660DirectoryRecord(long offset, uint block, uint length, byte flags, string identifier, DateTimeOffset? time) {
        Offset = offset; Block = block; Length = length; Flags = flags; Identifier = identifier; Time = time;
    }

    internal long Offset { get; }
    internal uint Block { get; }
    internal uint Length { get; }
    internal byte Flags { get; }
    internal bool IsDirectory => (Flags & 2) != 0;
    internal bool IsAssociated => (Flags & 4) != 0;
    internal bool HasNext => (Flags & 128) != 0;
    internal string Identifier { get; }
    internal DateTimeOffset? Time { get; }
    internal Iso9660RockRidge? RockRidge { get; set; }
    internal string Name => IsDirectory ? Identifier : StripVersion(Identifier);

    internal static Iso9660DirectoryRecord Parse(ReadOnlySpan<byte> bytes, long offset, bool joliet, out int systemUse) {
        if (bytes.Length < 34 || bytes[0] != bytes.Length) throw Corrupt(offset, "a complete directory record");
        if (bytes[1] != 0) throw new NotSupportedException("ISO 9660 extended attribute records are unsupported at byte " + (offset + 1) + ".");
        if (bytes[26] != 0 || bytes[27] != 0)
            throw new NotSupportedException("ISO 9660 interleaved file sections are unsupported at byte " + (offset + 26) + ".");
        if (Both16(bytes.Slice(28), offset + 28) != 1) throw Corrupt(offset + 28, "a record on the single volume");
        if ((bytes[25] & 0x60) != 0 || (bytes[25] & 0x86) is not (0 or 2 or 4 or 128 or 132))
            throw Corrupt(offset + 25, "valid ISO 9660 directory and file flags");
        int length = bytes[32];
        systemUse = 33 + length + ((length & 1) == 0 ? 1 : 0);
        if (length == 0 || systemUse > bytes.Length || (length & 1) == 0 && bytes[systemUse - 1] != 0)
            throw Corrupt(offset + 32, "a complete file identifier and its padding");
        string identifier = length == 1 && bytes[33] <= 1 ? (bytes[33] == 0 ? "." : "..")
            : Iso9660Wire.Name(bytes.Slice(33, length), joliet, offset + 33);
        if (identifier is "." or ".." && !(length == 1 && bytes[33] <= 1 && (bytes[25] & 2) != 0))
            throw Corrupt(offset + 33, "a valid dot directory identifier");
        return new Iso9660DirectoryRecord(offset, Both32(bytes.Slice(2), offset + 2), Both32(bytes.Slice(10), offset + 10),
            bytes[25], identifier, ReadTime(bytes.Slice(18, 7), offset + 18));
    }

    private static string StripVersion(string name) {
        if (name.Length <= 2 || !name.EndsWith(";1", StringComparison.Ordinal)) return name;
        int separator = name.Length - 2;
        int end = name[separator - 1] == '.' && separator > 1 ? separator - 1 : separator;
        return name.Substring(0, end);
    }
}
