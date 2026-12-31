using System.Globalization;
using System.Text;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12;

/// <summary>
/// The users who may edit a range without its password: SDDL text in SpreadsheetML (MS-DTYP 2.5.1), a self-relative
/// SECURITY_DESCRIPTOR in XLSB (MS-DTYP 2.4.6). Covers the owner, the group and the entries that allow or deny access.
/// </summary>
internal static class XlsbSecurityDescriptorCodec {
    private const int HeaderLength = 20, MaximumSubAuthorities = 15;
    private const ushort SelfRelative = 0x8000, HasAccessList = 0x0004, Defaulted = 0x000B;

    private static readonly (string Text, uint Value)[] ListFlags = { ("P", 0x1000), ("AR", 0x0100), ("AI", 0x0400) };
    private static readonly (string Text, uint Value)[] EntryFlags = { ("OI", 0x01), ("CI", 0x02), ("NP", 0x04), ("IO", 0x08), ("ID", 0x10) };

    // The combined rights come first, so that a mask is written with the fewest names.
    private static readonly (string Text, uint Value)[] Rights = {
        ("FA", 0x001F01FF), ("FX", 0x001200A0), ("FW", 0x00120116), ("FR", 0x00120089), ("KA", 0x000F003F), ("KR", 0x00020019), ("KX", 0x00020019), ("KW", 0x00020006),
        ("GR", 0x80000000), ("GW", 0x40000000), ("GX", 0x20000000), ("GA", 0x10000000), ("WO", 0x00080000), ("WD", 0x00040000), ("RC", 0x00020000), ("SD", 0x00010000),
        ("CC", 0x0001), ("DC", 0x0002), ("LC", 0x0004), ("SW", 0x0008), ("RP", 0x0010), ("WP", 0x0020), ("DT", 0x0040), ("LO", 0x0080), ("CR", 0x0100)
    };
    private const int CombinedRights = 8;

    /// <summary>The short names of accounts that are the same everywhere. Others, such as "DA", depend on the domain.</summary>
    private static readonly Dictionary<string, string> Accounts = new(StringComparer.Ordinal) {
        ["WD"] = "S-1-1-0", ["CO"] = "S-1-3-0", ["CG"] = "S-1-3-1", ["OW"] = "S-1-3-4", ["NU"] = "S-1-5-2", ["IU"] = "S-1-5-4", ["SU"] = "S-1-5-6", ["AN"] = "S-1-5-7",
        ["ED"] = "S-1-5-9", ["PS"] = "S-1-5-10", ["AU"] = "S-1-5-11", ["RC"] = "S-1-5-12", ["SY"] = "S-1-5-18", ["LS"] = "S-1-5-19", ["NS"] = "S-1-5-20", ["WR"] = "S-1-5-33",
        ["BA"] = "S-1-5-32-544", ["BU"] = "S-1-5-32-545", ["BG"] = "S-1-5-32-546", ["PU"] = "S-1-5-32-547", ["AO"] = "S-1-5-32-548", ["SO"] = "S-1-5-32-549",
        ["PO"] = "S-1-5-32-550", ["BO"] = "S-1-5-32-551", ["RE"] = "S-1-5-32-552", ["RU"] = "S-1-5-32-554", ["RD"] = "S-1-5-32-555", ["NO"] = "S-1-5-32-556",
        ["MU"] = "S-1-5-32-558", ["LU"] = "S-1-5-32-559", ["IS"] = "S-1-5-32-568", ["CY"] = "S-1-5-32-569", ["ER"] = "S-1-5-32-573", ["CD"] = "S-1-5-32-574",
        ["RA"] = "S-1-5-32-575", ["ES"] = "S-1-5-32-576", ["MS"] = "S-1-5-32-577", ["HA"] = "S-1-5-32-578", ["AA"] = "S-1-5-32-579", ["RM"] = "S-1-5-32-580",
        ["AC"] = "S-1-15-2-1", ["UD"] = "S-1-5-84-0-0-0-0-0"
    };
    private static readonly Dictionary<string, string> AccountNames = Accounts.ToDictionary(static pair => pair.Value, static pair => pair.Key, StringComparer.Ordinal);

    /// <summary>The descriptor as SDDL, or null when it is damaged or has something that the text would lose.</summary>
    internal static string? Read(byte[] data) {
        if (data.Length < HeaderLength || data[0] != 1) return null;
        uint control = (uint)(data[2] | data[3] << 8);
        uint known = ListFlags.Aggregate((uint)(SelfRelative | HasAccessList | Defaulted), static (value, flag) => value | flag.Value);
        // Audit entries (offset 12) and control bits of the resource manager have no place here.
        if ((control & SelfRelative) == 0 || (control & ~known) != 0 || UInt32(data, 12) != 0) return null;
        var text = new StringBuilder();
        foreach (var (prefix, field) in new[] { ("O:", 4), ("G:", 8) }) {
            uint offset = UInt32(data, field);
            if (offset == 0) continue;
            if (ReadAccount(data, offset, data.Length, out _) is not { } account) return null;
            text.Append(prefix).Append(account);
        }
        uint list = UInt32(data, 16);
        if ((control & HasAccessList) == 0) return list == 0 && text.Length != 0 ? text.ToString() : null;
        // No list at all means access for everyone, which the grammar has no text for.
        if (list == 0 || list > data.Length - 8) return null;
        int position = (int)list, end = position + UInt16(data, position + 2), count = UInt16(data, position + 4);
        if (data[position] is not (2 or 4) || end > data.Length || end < position + 8) return null;
        text.Append("D:");
        AppendNames(text, ListFlags, control);
        position += 8;
        for (int index = 0; index < count; index++) {
            if (end - position < 16) return null;
            int type = data[position], flags = data[position + 1], next = position + UInt16(data, position + 2);
            if (type > 1 || (flags & ~0x1F) != 0 || next > end || ReadAccount(data, (uint)position + 8, next, out int read) is not { } account || read != next) return null;
            text.Append(type == 0 ? "(A;" : "(D;");
            AppendNames(text, EntryFlags, (uint)flags);
            text.Append(';');
            AppendRights(text, UInt32(data, position + 4));
            text.Append(";;;").Append(account).Append(')');
            position = next;
        }
        return text.ToString();
    }

    /// <summary>Encodes SDDL text. Returns false with the part that can't be stored.</summary>
    internal static bool TryWrite(string text, out byte[] data, out string? reason) {
        data = Array.Empty<byte>();
        reason = null;
        uint control = SelfRelative;
        byte[]? owner = null, group = null, list = null;
        int position = 0;
        while (position < text.Length) {
            if (char.IsWhiteSpace(text[position])) {
                position++;
                continue;
            }
            char part = text[position];
            if (position + 1 >= text.Length || text[position + 1] != ':') return Fail(text.Substring(position), out reason);
            position += 2;
            if (part is 'O' or 'G' && (part == 'O' ? owner : group) == null) {
                int start = position;
                // The next part starts with a letter and a colon.
                while (position < text.Length && !(position + 1 < text.Length && text[position + 1] == ':')) position++;
                string account = text.Substring(start, position - start).Trim();
                if (WriteAccount(account) is not { } sid) return Fail(account, out reason);
                if (part == 'O') owner = sid; else group = sid;
            } else if (part == 'D' && list == null) {
                int start = position;
                while (position < text.Length && text[position] != '(' && !(position + 1 < text.Length && text[position + 1] == ':')) position++;
                string flags = text.Substring(start, position - start).Trim();
                if (!TryReadNames(ListFlags, flags, out uint value)) return Fail(flags, out reason);
                control |= HasAccessList | value;
                if (!TryWriteEntries(text, ref position, out list, out reason)) return false;
            } else return Fail(part + ":", out reason);
        }
        if (owner == null && group == null && list == null) return Fail(text, out reason);
        using var output = new MemoryStream();
        output.WriteByte(1);
        output.WriteByte(0);
        XlsbPayloadWriter.WriteUInt16(output, (ushort)control);
        int offset = HeaderLength;
        foreach (byte[]? part in new[] { owner, group, null, list }) {
            XlsbPayloadWriter.WriteUInt32(output, part == null ? 0U : (uint)offset);
            offset += part?.Length ?? 0;
        }
        foreach (byte[]? part in new[] { owner, group, list }) {
            if (part != null) output.Write(part, 0, part.Length);
        }
        data = output.ToArray();
        return true;
    }

    private static bool TryWriteEntries(string text, ref int position, out byte[]? list, out string? reason) {
        list = null;
        using var entries = new MemoryStream();
        int count = 0;
        while (true) {
            while (position < text.Length && char.IsWhiteSpace(text[position])) position++;
            if (position >= text.Length || text[position] != '(') break;
            int close = text.IndexOf(')', position);
            string entry = text.Substring(position, (close < 0 ? text.Length : close + 1) - position);
            string[] fields = entry.Trim('(', ')').Split(';').Select(static field => field.Trim()).ToArray();
            if (close < 0 || fields.Length != 6 || fields[0] is not ("A" or "D") || fields[3].Length != 0 || fields[4].Length != 0
                || !TryReadNames(EntryFlags, fields[1], out uint flags) || !TryReadRights(fields[2], out uint rights) || WriteAccount(fields[5]) is not { } account) {
                return Fail(entry, out reason);
            }
            entries.WriteByte(fields[0] == "A" ? (byte)0 : (byte)1);
            entries.WriteByte((byte)flags);
            XlsbPayloadWriter.WriteUInt16(entries, (ushort)(8 + account.Length));
            XlsbPayloadWriter.WriteUInt32(entries, rights);
            entries.Write(account, 0, account.Length);
            if (entries.Length > ushort.MaxValue - 8) {
                reason = "it has too many entries";
                return false;
            }
            count++;
            position = close + 1;
        }
        using var output = new MemoryStream();
        XlsbPayloadWriter.WriteUInt16(output, 2);
        XlsbPayloadWriter.WriteUInt16(output, (ushort)(8 + entries.Length));
        XlsbPayloadWriter.WriteUInt32(output, (uint)count);
        entries.WriteTo(output);
        list = output.ToArray();
        reason = null;
        return true;
    }

    private static bool Fail(string part, out string? reason) {
        reason = $"'{(part.Length > 80 ? part.Substring(0, 80) + "…" : part)}' is not supported";
        return false;
    }

    private static string? ReadAccount(byte[] data, uint offset, int end, out int next) {
        next = 0;
        if (offset < HeaderLength || offset > end - 8 || data[offset] != 1 || data[offset + 1] > MaximumSubAuthorities) return null;
        int start = (int)offset, count = data[start + 1];
        next = start + 8 + 4 * count;
        if (next > end) return null;
        ulong authority = 0;
        for (int index = 2; index < 8; index++) authority = authority << 8 | data[start + index];
        // A large authority is written as a hexadecimal number (MS-DTYP 2.4.2.1).
        var text = new StringBuilder("S-1-").Append(authority > uint.MaxValue ? "0x" + authority.ToString("X12", CultureInfo.InvariantCulture) : authority.ToString(CultureInfo.InvariantCulture));
        for (int index = 0; index < count; index++) text.Append('-').Append(UInt32(data, start + 8 + 4 * index).ToString(CultureInfo.InvariantCulture));
        string account = text.ToString();
        return AccountNames.TryGetValue(account, out string? name) ? name : account;
    }

    private static byte[]? WriteAccount(string text) {
        string[] parts = (Accounts.TryGetValue(text, out string? known) ? known : text).Split('-');
        if (parts.Length is < 3 or > 3 + MaximumSubAuthorities || parts[0] != "S" || parts[1] != "1") return null;
        bool isHexadecimal = parts[2].StartsWith("0x", StringComparison.OrdinalIgnoreCase);
        if (!ulong.TryParse(isHexadecimal ? parts[2].Substring(2) : parts[2], isHexadecimal ? NumberStyles.AllowHexSpecifier : NumberStyles.None, CultureInfo.InvariantCulture, out ulong authority)
            || authority > 0xFFFF_FFFF_FFFF) return null;
        var result = new byte[8 + 4 * (parts.Length - 3)];
        result[0] = 1;
        result[1] = (byte)(parts.Length - 3);
        for (int index = 7; index >= 2; index--, authority >>= 8) result[index] = (byte)authority;
        for (int index = 3; index < parts.Length; index++) {
            if (!uint.TryParse(parts[index], NumberStyles.None, CultureInfo.InvariantCulture, out uint value)) return null;
            for (int shift = 0; shift < 4; shift++) result[8 + 4 * (index - 3) + shift] = (byte)(value >> 8 * shift);
        }
        return result;
    }

    private static void AppendRights(StringBuilder text, uint rights) {
        foreach (var (name, value) in Rights.Take(CombinedRights)) {
            if (value != rights) continue;
            text.Append(name);
            return;
        }
        uint single = Rights.Skip(CombinedRights).Aggregate(0U, static (value, right) => value | right.Value);
        if ((rights & ~single) != 0) text.Append("0x").Append(rights.ToString("x", CultureInfo.InvariantCulture));
        else AppendNames(text, Rights.Skip(CombinedRights), rights);
    }

    private static bool TryReadRights(string text, out uint rights) {
        if (text.Length == 0 || !char.IsDigit(text[0])) return TryReadNames(Rights, text, out rights);
        if (text.StartsWith("0x", StringComparison.OrdinalIgnoreCase)) return uint.TryParse(text.Substring(2), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out rights);
        // A leading zero makes the number octal.
        if (text[0] != '0') return uint.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out rights);
        ulong value = 0;
        rights = 0;
        foreach (char digit in text) {
            if (digit is < '0' or > '7' || (value = value * 8 + (uint)(digit - '0')) > uint.MaxValue) return false;
        }
        rights = (uint)value;
        return true;
    }

    private static void AppendNames(StringBuilder text, IEnumerable<(string Text, uint Value)> names, uint value) {
        foreach (var (name, bit) in names) {
            if ((value & bit) != 0) text.Append(name);
        }
    }

    private static bool TryReadNames((string Text, uint Value)[] names, string text, out uint value) {
        value = 0;
        for (int position = 0; position < text.Length;) {
            (string Text, uint Value) match = names.FirstOrDefault(name => string.CompareOrdinal(text, position, name.Text, 0, name.Text.Length) == 0);
            if (match.Text == null) return false;
            value |= match.Value;
            position += match.Text.Length;
        }
        return true;
    }

    private static uint UInt32(byte[] data, int offset) => XlsbFormulaTokenScanner.ReadUInt32(data, offset);

    private static int UInt16(byte[] data, int offset) => data[offset] | data[offset + 1] << 8;
}
