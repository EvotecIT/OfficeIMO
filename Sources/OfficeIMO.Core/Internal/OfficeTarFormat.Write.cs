using System.Globalization;
using System.Text;

namespace OfficeIMO.Core.Internal;

/// <summary>One pax record kept as stored. The key maps each byte to one character, so any key survives a round trip.</summary>
internal readonly struct TarPaxRecord {
    internal TarPaxRecord(string key, byte[] value) { Key = key; Value = value; }
    internal string Key { get; }
    internal byte[] Value { get; }
}

internal static partial class OfficeTarFormat {
    // Largest value of an eleven-digit octal field (077777777777 octal); C# has no octal literals.
    internal const long OctalSizeLimit = 8_589_934_591L;
    internal const int Record = 20 * Block;
    private static readonly byte[] Zeros = new byte[Block];

    /// <summary>Writes one member header, after a pax header when the name, size, time or link target does not fit ustar.
    /// Returns the bytes written.</summary>
    /// <param name="output">Receives the header blocks.</param>
    /// <param name="block">A 512-byte buffer that is refilled for every header.</param>
    /// <param name="name">Member name; directories end with '/'.</param>
    /// <param name="type">Member type flag.</param>
    /// <param name="size">Content bytes that follow.</param>
    /// <param name="seconds">Modification time in Unix seconds.</param>
    /// <param name="mode">Unix permission bits.</param>
    /// <param name="linkName">Link target, if any.</param>
    /// <param name="extensions">Stored pax records to repeat.</param>
    internal static long WriteHeader(Stream output, byte[] block, string name, char type, long size, long seconds, int mode,
        string? linkName = null, byte[]? extensions = null) {
        long written = 0;
        byte[] nameBytes = Encoding.UTF8.GetBytes(name);
        bool ascii = IsAscii(nameBytes);
        bool split = TrySplit(nameBytes, out int prefixLength);
        var pax = new List<TarPaxRecord>();
        if (!ascii || !split) pax.Add(new TarPaxRecord("path", nameBytes));
        if (size > OctalSizeLimit) pax.Add(DecimalRecord("size", size));
        if (seconds < 0 || seconds > OctalSizeLimit) pax.Add(DecimalRecord("mtime", seconds));
        byte[]? linkBytes = linkName == null ? null : Encoding.UTF8.GetBytes(linkName);
        bool linkFits = linkBytes == null || linkBytes.Length <= 100 && IsAscii(linkBytes);
        if (!linkFits) pax.Add(new TarPaxRecord("linkpath", linkBytes!));
        if (pax.Count > 0 || extensions != null) {
            byte[] records = PaxRecords(pax, extensions);
            string baseName = name.TrimEnd('/');
            baseName = baseName.Substring(baseName.LastIndexOf('/') + 1);
            WriteBlock(Placeholder("PaxHeaders/" + baseName), 'x', records.Length, 0x1a4, 0, null);
            output.Write(records, 0, records.Length);
            int padding = Padding(records.Length);
            output.Write(Zeros, 0, padding);
            written += records.Length + padding;
        }
        byte[]? linkField = linkBytes == null ? null : linkFits ? linkBytes : Placeholder(linkName!);
        if (ascii && split) WriteBlock(nameBytes, type, size, mode, prefixLength, linkField);
        else WriteBlock(Placeholder(name), type, size, mode, 0, linkField);
        return written;

        void WriteBlock(byte[] memberName, char memberType, long memberSize, int memberMode, int prefix, byte[]? link) {
            FillHeader(block, memberName, memberType, memberSize, seconds, memberMode, prefix, link);
            output.Write(block, 0, Block);
            written += Block;
        }
    }

    /// <summary>Writes one member header with a GNU long-name member in front when the name needs it, and names in plain UTF-8.
    /// For readers that do not know pax headers. Returns the bytes written.</summary>
    internal static long WriteGnuHeader(Stream output, byte[] block, string name, char type, long size, long seconds, int mode) {
        const int nameField = 100;
        long written = Block;
        byte[] nameBytes = Encoding.UTF8.GetBytes(name);
        if (nameBytes.Length > nameField) {
            int length = nameBytes.Length + 1;
            FillHeader(block, Encoding.ASCII.GetBytes("././@LongLink"), 'L', length, 0, 0x1a4, 0);
            output.Write(block, 0, Block);
            output.Write(nameBytes, 0, nameBytes.Length);
            // The name ends with one zero byte, followed by the padding.
            output.Write(Zeros, 0, 1);
            output.Write(Zeros, 0, Padding(length));
            written += Block + length + Padding(length);
            // The field keeps the start of the name; it must not end inside a character.
            int end = nameField;
            while (end > 0 && (nameBytes[end] & 0xC0) == 0x80) end--;
            Array.Resize(ref nameBytes, end);
        }
        FillHeader(block, nameBytes, type, size, seconds, mode, 0);
        output.Write(block, 0, Block);
        return written;
    }

    /// <summary>Zero bytes that follow content of the given length up to the next block.</summary>
    internal static int Padding(long length) => (int)((Block - length % Block) % Block);

    private static bool IsAscii(byte[] text) {
        foreach (byte value in text) if (value >= 128) return false;
        return true;
    }

    private static bool TrySplit(byte[] name, out int prefixLength) {
        prefixLength = 0;
        if (name.Length <= 100) return true;
        // ustar stores longer names as prefix (up to 155 bytes) + '/' + name (up to 100 bytes).
        for (int index = Math.Min(155, name.Length - 2); index > 0; index--) {
            if (name[index] != '/') continue;
            if (name.Length - index - 1 > 100) return false;
            prefixLength = index;
            return true;
        }
        return false;
    }

    private static byte[] Placeholder(string name) {
        // A deterministic ASCII stand-in for readers that ignore pax; pax-aware readers use the "path" record.
        var builder = new StringBuilder();
        foreach (char character in name) builder.Append(character < 128 && character >= 32 ? character : '_');
        string text = builder.ToString();
        if (text.Length > 100) text = text.Substring(text.Length - 100);
        return Encoding.ASCII.GetBytes(text);
    }

    private static TarPaxRecord DecimalRecord(string key, long value) =>
        new(key, Encoding.ASCII.GetBytes(value.ToString(CultureInfo.InvariantCulture)));

    /// <summary>Adds a pax modification time with its fraction of a second after a member's other pax records.</summary>
    internal static byte[] AppendTime(byte[]? extensions, DateTimeOffset time) {
        long ticks = (time - DateTimeOffset.FromUnixTimeSeconds(0)).Ticks, positive = Math.Abs(ticks);
        string text = (ticks < 0 ? "-" : string.Empty) + (positive / TimeSpan.TicksPerSecond).ToString(CultureInfo.InvariantCulture)
            + "." + (positive % TimeSpan.TicksPerSecond).ToString("D7", CultureInfo.InvariantCulture).TrimEnd('0');
        byte[] record = PaxRecords(new List<TarPaxRecord> { new("mtime", Encoding.ASCII.GetBytes(text)) }, null);
        return extensions == null ? record : extensions.Concat(record).ToArray();
    }

    private static byte[] PaxRecords(List<TarPaxRecord> records, byte[]? extensions) {
        var output = new MemoryStream();
        foreach (TarPaxRecord record in records) {
            // The record is "length key=value\n", and the length counts its own digits.
            int body = record.Key.Length + record.Value.Length + 3, length = body + 1;
            while (length.ToString(CultureInfo.InvariantCulture).Length + body != length) length++;
            foreach (char character in length.ToString(CultureInfo.InvariantCulture) + " " + record.Key + "=") output.WriteByte((byte)character);
            output.Write(record.Value, 0, record.Value.Length);
            output.WriteByte((byte)'\n');
        }
        if (extensions != null) output.Write(extensions, 0, extensions.Length);
        return output.ToArray();
    }

    private static void FillHeader(byte[] block, byte[] name, char type, long size, long seconds, int mode, int prefixLength, byte[]? linkName = null) {
        Array.Clear(block, 0, Block);
        if (prefixLength > 0) {
            Array.Copy(name, 0, block, 345, prefixLength);
            Array.Copy(name, prefixLength + 1, block, 0, name.Length - prefixLength - 1);
        } else Array.Copy(name, 0, block, 0, name.Length);
        Octal(block, 100, 8, mode);
        Octal(block, 108, 8, 0);
        Octal(block, 116, 8, 0);
        if (size > OctalSizeLimit) {
            // GNU base-256 for readers without pax; the pax "size" record is authoritative.
            block[124] = 0x80;
            for (int index = 0; index < 8; index++) block[135 - index] = (byte)(size >> (8 * index));
        } else Octal(block, 124, 12, size);
        Octal(block, 136, 12, seconds < 0 || seconds > OctalSizeLimit ? 0 : seconds);
        block[156] = (byte)type;
        if (linkName != null) Array.Copy(linkName, 0, block, 157, linkName.Length);
        block[257] = (byte)'u'; block[258] = (byte)'s'; block[259] = (byte)'t'; block[260] = (byte)'a'; block[261] = (byte)'r';
        block[263] = (byte)'0'; block[264] = (byte)'0';
        Octal(block, 329, 8, 0);
        Octal(block, 337, 8, 0);
        for (int index = 148; index < 156; index++) block[index] = (byte)' ';
        long checksum = 0;
        foreach (byte value in block) checksum += value;
        Octal(block, 148, 7, checksum);
        block[155] = (byte)' ';
    }

    private static void Octal(byte[] block, int offset, int length, long value) {
        for (int index = length - 2; index >= 0; index--) {
            block[offset + index] = (byte)('0' + (int)(value & 7));
            value >>= 3;
        }
        if (value != 0) throw new InvalidOperationException("A TAR header value does not fit its octal field.");
        block[offset + length - 1] = 0;
    }
}
