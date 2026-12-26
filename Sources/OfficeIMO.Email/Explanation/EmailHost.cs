using System.Net;

namespace OfficeIMO.Email;

/// <summary>A link reduced to the parts the checks need. Hosts follow the lenient rules browsers use.</summary>
internal sealed class EmailLinkTarget {
    private EmailLinkTarget(string scheme, string? userName, string host, string display) {
        Scheme = scheme;
        UserName = userName;
        Host = host;
        Display = display;
    }

    internal string Scheme { get; }

    /// <summary>User name before the host, or null. A password is never kept.</summary>
    internal string? UserName { get; }

    /// <summary>Normalized host: ASCII in lowercase, or an IP address in its usual form.</summary>
    internal string Host { get; }

    /// <summary>Link without password, query and fragment.</summary>
    internal string Display { get; }

    internal static EmailLinkTarget? Parse(string value) {
        if (value.Length > EmailHost.MaxLinkCharacters) return null;
        value = RemoveIgnored(value);
        string scheme;
        int position;
        if (StartsWithHost(value)) {
            scheme = "https";
            position = 0;
        } else {
            int colon = value.IndexOf(':');
            if (colon <= 0 || colon > 10) return null;
            scheme = value.Substring(0, colon).ToLowerInvariant();
            position = colon + 1;
        }
        if (scheme == "mailto") {
            int query = value.IndexOf('?');
            string address = Unescape(value.Substring(position, (query < 0 ? value.Length : query) - position));
            int comma = address.IndexOf(',');
            if (comma >= 0) address = address.Substring(0, comma);
            int at = address.LastIndexOf('@');
            if (at < 0 || at == address.Length - 1) return null;
            return new EmailLinkTarget(scheme, null, EmailHost.Normalize(address.Substring(at + 1)), "mailto:" + address);
        }
        if (scheme is not ("http" or "https" or "ftp")) return null;

        while (position < value.Length && value[position] is '/' or '\\') position++;
        int end = position;
        while (end < value.Length && value[end] is not ('/' or '\\' or '?' or '#')) end++;
        string authority = value.Substring(position, end - position);
        string? userName = null;
        int credentials = authority.LastIndexOf('@');
        if (credentials >= 0) {
            string user = authority.Substring(0, credentials);
            int password = user.IndexOf(':');
            userName = Unescape(password < 0 ? user : user.Substring(0, password));
            authority = authority.Substring(credentials + 1);
        }
        int portStart = authority.LastIndexOf(':');
        if (portStart >= 0 && portStart > authority.LastIndexOf(']')) authority = authority.Substring(0, portStart);
        if (authority.Length == 0) return null;
        string host = EmailHost.Normalize(authority);
        int pathEnd = end;
        while (pathEnd < value.Length && value[pathEnd] is not ('?' or '#')) pathEnd++;
        string display = scheme + "://" + (userName == null ? string.Empty : userName + "@") + authority +
            value.Substring(end, pathEnd - end) + (pathEnd < value.Length ? value[pathEnd] + "..." : string.Empty);
        return new EmailLinkTarget(scheme, userName, host, display);
    }

    /// <summary>Removes characters browsers ignore in a link, which can be used to disguise one.</summary>
    internal static string RemoveIgnored(string value) {
        if (value.IndexOfAny(Ignored) >= 0) value = string.Concat(value.Where(character => character is not ('\t' or '\r' or '\n')));
        int start = 0;
        int end = value.Length;
        while (start < end && (value[start] <= ' ' || char.IsWhiteSpace(value[start]))) start++;
        while (end > start && (value[end - 1] <= ' ' || char.IsWhiteSpace(value[end - 1]))) end--;
        return value.Substring(start, end - start);
    }

    /// <summary>True when a link starts with two slashes of either kind, which name a host of its own.</summary>
    internal static bool StartsWithHost(string value) => value.Length > 1 && value[0] is '/' or '\\' && value[1] is '/' or '\\';

    /// <summary>Removes characters without a shape of their own. They can split a name without a reader seeing it.</summary>
    internal static string RemoveInvisible(string text) => text.Any(IsInvisible) ? string.Concat(text.Where(character => !IsInvisible(character))) : text;

    private static bool IsInvisible(char character) => character > 127 && CharUnicodeInfo.GetUnicodeCategory(character) == UnicodeCategory.Format ||
        character == '\u00AD';

    /// <summary>Removes passwords, query strings and fragments from the links in a text.</summary>
    internal static string Redact(string text) {
        if (text.IndexOfAny(Sensitive) < 0) return text;
        string[] words = text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        for (int index = 0; index < words.Length; index++) {
            // Read the word as the checks do, and keep its original form when there is nothing to remove.
            string word = RemoveInvisible(words[index]);
            string redacted = RedactWord(word);
            if (redacted.Length != word.Length || redacted != word) words[index] = redacted;
        }
        return string.Join(" ", words);
    }

    private static string RedactWord(string word) {
        // A query follows a host or a slash. In "Invoice#12.pdf" or "Q?https://..." the first of these characters is ordinary text.
        int host = word.IndexOfAny(new[] { '.', '/', '\\', '[' });
        int query = host < 0 ? -1 : word.IndexOfAny(new[] { '?', '#' }, host);
        if (query >= 0 && query < word.Length - 1) word = word.Substring(0, query + 1) + "...";
        // A user name and password stand between a slash, or the start of the word, and the last "@" before the next slash.
        var result = new StringBuilder(word.Length);
        int start = 0;
        while (start < word.Length) {
            int end = word.IndexOfAny(Slashes, start);
            if (end < 0) end = word.Length;
            string part = word.Substring(start, end - start);
            int colon = part.IndexOf(':');
            int at = part.LastIndexOf('@');
            if (colon >= 0 && at > colon + 1 && !(start == 0 && part.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) && part.IndexOf(':', 7) < 0)) {
                part = part.Substring(0, colon + 1) + "..." + part.Substring(at);
            } else if (colon >= 0 && at < 0 && start >= 3 && word[start - 3] == ':' && part[0] != '[' && part.Skip(colon + 1).Any(character => character is < '0' or > '9')) {
                // The text was cut off before the "@", so this can be the beginning of a password.
                part = part.Substring(0, colon + 1) + "...";
            }
            result.Append(part);
            if (end < word.Length) result.Append(word[end]);
            start = end + 1;
        }
        return result.ToString();
    }

    private static readonly char[] Slashes = { '/', '\\' };
    private static readonly char[] Sensitive = { '?', '#', '@', ':' };
    private static readonly char[] Ignored = { '\t', '\r', '\n' };

    private static string Unescape(string value) => value.IndexOf('%') < 0 ? value : Uri.UnescapeDataString(value);
}

/// <summary>Host names: normalization, relation, IP addresses and mixed scripts.</summary>
internal static class EmailHost {
    internal const int MaxLinkCharacters = 8192;
    private static readonly IdnMapping Idn = new IdnMapping();

    /// <summary>Returns the ASCII form in lowercase, an IP address in its usual form, or the lowercase input when it is not a valid host.</summary>
    internal static string Normalize(string host) {
        if (host.IndexOf('%') >= 0) host = Uri.UnescapeDataString(host);
        host = host.Trim().TrimEnd('.', '\u3002', '\uFF0E', '\uFF61');
        if (host.Length > 1 && host[0] == '[' && host[host.Length - 1] == ']') {
            string literal = host.Substring(1, host.Length - 2);
            if (literal.StartsWith("IPv6:", StringComparison.OrdinalIgnoreCase)) literal = literal.Substring(5);
            return IPAddress.TryParse(literal, out IPAddress? address) ? address.ToString() : host.ToLowerInvariant();
        }
        string ascii;
        try {
            ascii = host.Length is 0 or > 1000 ? host.ToLowerInvariant() : Idn.GetAscii(host).ToLowerInvariant();
        } catch (ArgumentException) {
            ascii = host.ToLowerInvariant();
        }
        return ParseIPv4(ascii) ?? ascii;
    }

    /// <summary>The form with readable international characters.</summary>
    internal static string ToUnicode(string host) {
        try {
            return host.IndexOf("xn--", StringComparison.Ordinal) < 0 ? host : Idn.GetUnicode(host);
        } catch (ArgumentException) {
            return host;
        }
    }

    internal static bool IsIPAddress(string normalized) => normalized.IndexOf(':') >= 0
        ? IPAddress.TryParse(normalized, out _)
        : ParseIPv4(normalized) != null;

    /// <summary>True for an IPv4 address of RFC 1918 and an IPv6 unique local address (RFC 4193).</summary>
    internal static bool IsPrivateNetworkAddress(string normalized) {
        if (!IPAddress.TryParse(normalized, out IPAddress? address)) return false;
        if (address.IsIPv4MappedToIPv6) address = address.MapToIPv4();
        byte[] bytes = address.GetAddressBytes();
        return bytes.Length == 4
            ? bytes[0] == 10 || bytes[0] == 172 && bytes[1] is >= 16 and <= 31 || bytes[0] == 192 && bytes[1] == 168
            : (bytes[0] & 0xFE) == 0xFC;
    }

    /// <summary>True when two hosts are the same or one is a subdomain of the other. Which registrar owns them is not known here.</summary>
    internal static bool AreRelated(string first, string second) {
        if (first.Equals(second, StringComparison.OrdinalIgnoreCase)) return true;
        if (IsIPAddress(first) || IsIPAddress(second)) return false;
        return IsSubdomain(first, second) || IsSubdomain(second, first);
    }

    /// <summary>
    /// True when two hosts look like parts of one organization, such as news.example.com and shop.example.com. A short second
    /// label, as in co.uk, does not count. This only softens a finding, because a complete rule needs the public suffix list.
    /// </summary>
    internal static bool ShareParent(string first, string second) {
        if (IsIPAddress(first) || IsIPAddress(second)) return false;
        string[] left = first.Split('.');
        string[] right = second.Split('.');
        if (left.Length < 2 || right.Length < 2) return false;
        string name = left[left.Length - 2];
        return left[left.Length - 1].Equals(right[right.Length - 1], StringComparison.OrdinalIgnoreCase) &&
            name.Equals(right[right.Length - 2], StringComparison.OrdinalIgnoreCase) && name.Length > 3;
    }

    private static bool IsSubdomain(string host, string parent) => parent.IndexOf('.') > 0 && host.Length > parent.Length &&
        host[host.Length - parent.Length - 1] == '.' && host.EndsWith(parent, StringComparison.OrdinalIgnoreCase);

    // Browsers accept one to four numbers, each decimal, octal or hexadecimal, and the last one fills the remaining bytes.
    private static string? ParseIPv4(string host) {
        string[] parts = host.Split('.');
        if (parts.Length > 4) return null;
        ulong address = 0;
        for (int index = 0; index < parts.Length; index++) {
            if (!TryParseNumber(parts[index], out ulong number)) return null;
            if (index < parts.Length - 1) {
                if (number > 255) return null;
                address |= number << (8 * (3 - index));
            } else {
                if (number >= 1UL << (8 * (5 - parts.Length))) return null;
                address |= number;
            }
        }
        return string.Join(".", new[] { address >> 24, address >> 16 & 255, address >> 8 & 255, address & 255 }
            .Select(part => part.ToString(CultureInfo.InvariantCulture)));
    }

    private static bool TryParseNumber(string text, out ulong number) {
        number = 0;
        int radix = 10;
        int start = 0;
        if (text.StartsWith("0x", StringComparison.OrdinalIgnoreCase)) {
            radix = 16;
            start = 2;
        } else if (text.Length > 1 && text[0] == '0') {
            radix = 8;
            start = 1;
        }
        if (text.Length == 0 || text.Length > 40) return false;
        for (int index = start; index < text.Length; index++) {
            char character = text[index];
            int digit = character is >= '0' and <= '9' ? character - '0'
                : character is >= 'a' and <= 'f' ? character - 'a' + 10
                : character is >= 'A' and <= 'F' ? character - 'A' + 10 : 99;
            if (digit >= radix) return false;
            number = number * (ulong)radix + (ulong)digit;
            if (number > uint.MaxValue) return false;
        }
        return true;
    }

    /// <summary>
    /// Names the scripts of the first label that mixes scripts which ordinary names do not mix, such as Latin and Cyrillic.
    /// Latin next to Chinese, Japanese or Korean is ordinary (Unicode UTS 39, highly restrictive profile).
    /// </summary>
    internal static string? FindMixedScripts(string unicodeHost) {
        foreach (string label in unicodeHost.Split('.')) {
            Script scripts = Script.None;
            for (int index = 0; index < label.Length; index++) {
                int codePoint = label[index];
                if (char.IsHighSurrogate(label[index]) && index + 1 < label.Length && char.IsLowSurrogate(label[index + 1])) {
                    codePoint = char.ConvertToUtf32(label[index], label[++index]);
                }
                scripts |= GetScript(codePoint);
            }
            Script outsideEastAsian = scripts & ~(Script.Latin | Script.Han | Script.Kana | Script.Hangul | Script.Bopomofo);
            Script eastAsian = scripts & (Script.Kana | Script.Hangul | Script.Bopomofo);
            bool mixed = outsideEastAsian != 0 ? (scripts & (scripts - 1)) != 0 : (eastAsian & (eastAsian - 1)) != 0;
            if (mixed) return scripts.ToString();
        }
        return null;
    }

    [Flags]
    private enum Script {
        None = 0, Latin = 1, Greek = 2, Cyrillic = 4, Armenian = 8, Hebrew = 16, Arabic = 32, Indic = 64, Thai = 128,
        Georgian = 256, Hangul = 512, Ethiopic = 1024, Cherokee = 2048, Kana = 4096, Bopomofo = 8192, Han = 16384
    }

    private static Script GetScript(int codePoint) => codePoint switch {
        >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= 0xC0 and <= 0x24F and not (0xD7 or 0xF7) or >= 0x250 and <= 0x2AF
            or >= 0x1D00 and <= 0x1D25 or >= 0x1E00 and <= 0x1EFF or >= 0xA720 and <= 0xA7FF or >= 0xAB30 and <= 0xAB64 => Script.Latin,
        >= 0x370 and <= 0x3FF or >= 0x1F00 and <= 0x1FFF => Script.Greek,
        >= 0x400 and <= 0x52F or >= 0x1C80 and <= 0x1C8F or >= 0x2DE0 and <= 0x2DFF or >= 0xA640 and <= 0xA69F => Script.Cyrillic,
        >= 0x530 and <= 0x58F => Script.Armenian,
        >= 0x590 and <= 0x5FF => Script.Hebrew,
        >= 0x600 and <= 0x6FF or >= 0x750 and <= 0x77F or >= 0x8A0 and <= 0x8FF => Script.Arabic,
        >= 0x900 and <= 0xDFF => Script.Indic,
        >= 0xE00 and <= 0xE7F => Script.Thai,
        >= 0x10A0 and <= 0x10FF or >= 0x2D00 and <= 0x2D2F => Script.Georgian,
        >= 0x1100 and <= 0x11FF or >= 0x3130 and <= 0x318F or >= 0xAC00 and <= 0xD7AF => Script.Hangul,
        >= 0x1200 and <= 0x139F => Script.Ethiopic,
        >= 0x13A0 and <= 0x13FF or >= 0xAB70 and <= 0xABBF => Script.Cherokee,
        >= 0x3041 and <= 0x30FA or >= 0x30FC and <= 0x30FF or >= 0x31F0 and <= 0x31FF => Script.Kana,
        >= 0x3105 and <= 0x312F => Script.Bopomofo,
        0x3005 or 0x3007 or >= 0x3400 and <= 0x4DBF or >= 0x4E00 and <= 0x9FFF or >= 0xF900 and <= 0xFAFF
            or >= 0x20000 and <= 0x323AF => Script.Han,
        _ => Script.None
    };
}
