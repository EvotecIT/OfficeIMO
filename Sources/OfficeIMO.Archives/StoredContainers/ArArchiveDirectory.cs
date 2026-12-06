using System.Text;

namespace OfficeIMO.Archives;

/// <summary>Reads ordinary System V/GNU and BSD ar records. Linker indexes never supply member names or data offsets.</summary>
internal static class ArArchiveDirectory {
    private static readonly byte[] Magic = Encoding.ASCII.GetBytes("!<arch>\n");
    private static readonly byte[] ThinMagic = Encoding.ASCII.GetBytes("!<thin>\n");
    private const int HeaderSize = 60;

    internal static bool HasSignature(byte[] data, int length) => Matches(data, length, Magic);
    internal static bool IsThin(byte[] data, int length) => Matches(data, length, ThinMagic);

    internal static void Read(PackageArchiveIndex archive, CancellationToken token) {
        var header = new byte[HeaderSize];
        archive.Fill(header, Magic.Length, token);
        if (!HasSignature(header, Magic.Length)) throw archive.Corrupt(0, "the ar signature");
        archive.ChargeWork(Magic.Length);
        Dictionary<int, string>? nameTable = null;
        while (archive.Position < archive.Length) {
            long offset = archive.Position;
            archive.ChargeWork(HeaderSize);
            archive.Fill(header, HeaderSize, token);
            if (header[58] != 96 || header[59] != '\n') throw archive.Corrupt(offset + 58, "the ar member header terminator");
            long size = archive.Number(header, 48, 10, 10, offset + 48, allowBlank: true);
            int sizeEnd = 58;
            while (sizeEnd > 48 && header[sizeEnd - 1] == ' ') sizeEnd--;
            if (sizeEnd == 48) throw archive.Corrupt(offset + 48, "the ar member size");
            long dataOffset = archive.Position;
            archive.CheckSpan(dataOffset, size + (size & 1));
            long end = dataOffset + size;
            int tokenLength = 16;
            while (tokenLength > 0 && header[tokenLength - 1] == ' ') tokenLength--;
            string identifier = Encoding.ASCII.GetString(header, 0, tokenLength);
            if (identifier == "//") {
                if (nameTable != null || archive.Entries.Count != 0) throw archive.Corrupt(offset, "one GNU name table before ordinary ar members");
                nameTable = ReadNames(archive, size, token);
            } else if (identifier is "/" or "/SYM64/") {
                if (offset != Magic.Length) throw archive.Corrupt(offset, "the GNU linker index before ordinary ar members");
            } else {
                string name = ReadName(archive, header, tokenLength, identifier, nameTable, end, offset, token);
                if (offset != Magic.Length || !IsBsdSymbolIndex(name)) {
                    long seconds = ReadTime(archive, header, offset);
                    archive.Number(header, 28, 6, 10, offset + 28, allowBlank: true);
                    archive.Number(header, 34, 6, 10, offset + 34, allowBlank: true);
                    int mode = (int)archive.Number(header, 40, 8, 8, offset + 40, allowBlank: true) & 4095;
                    DateTimeOffset? time = seconds is < -62135596800 or > 253402300799 ? null : DateTimeOffset.FromUnixTimeSeconds(seconds);
                    archive.Add(name, archive.Position, end - archive.Position, ArchiveEntryKind.File, time, mode);
                }
            }
            archive.Position = end;
            if ((size & 1) != 0) {
                archive.ChargeWork(1);
                archive.Fill(header, 1, token);
                if (header[0] != '\n') throw archive.Corrupt(end, "one ar newline pad byte");
            }
        }
    }

    private static string ReadName(PackageArchiveIndex archive, byte[] header, int count, string identifier,
        Dictionary<int, string>? names, long end, long offset, CancellationToken token) {
        if (identifier.StartsWith("#1/", StringComparison.Ordinal)) {
            long length = archive.Number(header, 3, count - 3, 10, offset + 3);
            if (length == 0 || length > end - archive.Position) throw archive.Corrupt(offset, "the BSD name inside its ar member");
            // UTF-8 name and optional NUL padding are part of the member size.
            ArchiveLimits.Check(length, Math.Min(int.MaxValue, 4L * archive.PathLength + 8), nameof(ArchiveInspectionOptions.MaxPathLength));
            archive.ChargeMetadata(length);
            archive.ChargeWork(length);
            long nameOffset = archive.Position;
            var name = new byte[checked((int)length)];
            archive.Fill(name, name.Length, token);
            int used = name.Length;
            while (used > 0 && name[used - 1] == 0) used--;
            return archive.DecodeName(name, 0, used, nameOffset);
        }
        if (identifier.StartsWith("/", StringComparison.Ordinal) && identifier.Length > 1) {
            long index = archive.Number(header, 1, count - 1, 10, offset + 1);
            if (index > int.MaxValue || names == null || !names.TryGetValue((int)index, out string? name))
                throw archive.Corrupt(offset, "a reference to the start of a GNU ar name");
            return name;
        }
        if (count > 0 && header[count - 1] == '/') count--;
        return archive.DecodeName(header, 0, count, offset);
    }

    private static Dictionary<int, string> ReadNames(PackageArchiveIndex archive, long size, CancellationToken token) {
        long offset = archive.Position;
        ArchiveLimits.Check(size, int.MaxValue, nameof(ArchiveInspectionOptions.MaxMetadataBytes));
        archive.ChargeMetadata(size);
        archive.ChargeWork(size);
        var data = new byte[(int)size];
        archive.Fill(data, data.Length, token);
        var result = new Dictionary<int, string>();
        int start = 0;
        while (start < data.Length) {
            token.ThrowIfCancellationRequested();
            // GNU ar can include an extra newline in the table member's declared size.
            if (start == data.Length - 1 && data[start] == '\n') break;
            int newline = Array.IndexOf(data, (byte)'\n', start);
            if (newline < start + 2 || data[newline - 1] != '/') throw archive.Corrupt(offset + start, "a GNU ar name terminated by slash and newline");
            int count = newline - start - 1;
            ArchiveLimits.Check(count, 4L * archive.PathLength, nameof(ArchiveInspectionOptions.MaxPathLength));
            archive.ChargeMetadata(96 + 2L * count);
            result.Add(start, archive.DecodeName(data, start, count, offset + start));
            start = newline + 1;
        }
        return result;
    }

    private static long ReadTime(PackageArchiveIndex archive, byte[] header, long headerOffset) {
        int start = 16;
        while (start < 28 && header[start] == ' ') start++;
        int end = 28;
        while (end > start && header[end - 1] == ' ') end--;
        if (start == end) return 0;
        bool negative = header[start] == '-';
        if (negative && ++start == end) throw archive.Corrupt(headerOffset + start, "an ar modification time");
        long seconds = archive.Number(header, start, end - start, 10, headerOffset + start);
        return negative ? -seconds : seconds;
    }

    internal static bool IsBsdSymbolIndex(string name) =>
        name is "__.SYMDEF" or "__.SYMDEF SORTED" or "__.SYMDEF_64" or "__.SYMDEF_64 SORTED";

    private static bool Matches(byte[] data, int length, byte[] signature) {
        if (length < signature.Length) return false;
        for (int i = 0; i < signature.Length; i++) if (data[i] != signature[i]) return false;
        return true;
    }
}
