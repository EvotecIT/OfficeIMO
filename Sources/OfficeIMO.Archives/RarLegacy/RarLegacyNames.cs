using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Decodes the three forms of a legacy RAR name field. Callers check path safety on the decoded name.</summary>
internal static class RarLegacyNames {
    private static readonly UTF8Encoding Utf8 = new(false, true);

    internal static string DecodeName(byte[] header, int start, int length, bool unicode, int? codePage) {
        int separator = Array.IndexOf(header, (byte)0, start, length);
        string name;
        if (!unicode) {
            if (separator >= 0) throw Invalid("The legacy RAR member name contains a zero byte.");
            name = DecodeBytes(header, start, length, codePage, "member name");
        } else if (separator >= 0) {
            name = DecodeCompact(header, start, separator - start, separator + 1, start + length);
        } else {
            try { name = Utf8.GetString(header, start, length); }
            catch (DecoderFallbackException error) { throw ArchiveCorruption.Create("The legacy RAR member name is not valid UTF-8.", error); }
        }
        if (name.Length == 0 || name.IndexOf('\0') >= 0 || HasLoneSurrogate(name))
            throw Invalid("The legacy RAR member name is empty or holds an invalid character.");
        return name;
    }

    /// <summary>Decodes bytes whose encoding the format does not record: ASCII or strict UTF-8, then the caller's code page.</summary>
    internal static string DecodeBytes(byte[] bytes, int start, int length, int? codePage, string field) {
        try {
            // ASCII is a subset, so one strict attempt covers both.
            return Utf8.GetString(bytes, start, length);
        } catch (DecoderFallbackException) when (codePage != Utf8.CodePage) { }
        catch (DecoderFallbackException error) { throw ArchiveCorruption.Create($"The legacy RAR {field} is not valid in the selected code page.", error); }
        if (codePage is not int page)
            throw new NotSupportedException($"A legacy RAR {field} is not valid UTF-8 and the archive does not record its encoding. "
                + "Set ZipLegacyCodePage to the code page it was written in.");
        try {
            return OfficeCodePages.GetEncoding(page, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback).GetString(bytes, start, length);
        } catch (DecoderFallbackException error) { throw ArchiveCorruption.Create($"The legacy RAR {field} is not valid in the selected code page.", error); }
        catch (ArgumentException error) { throw new NotSupportedException($"Unsupported legacy RAR {field} encoding.", error); }
    }

    internal static bool HasLoneSurrogate(string text) {
        for (int i = 0; i < text.Length; i++) {
            if (!char.IsSurrogate(text[i])) continue;
            if (i + 1 == text.Length || !char.IsSurrogatePair(text[i], text[i + 1])) return true;
            i++;
        }
        return false;
    }

    /// <summary>Expands the compact form, whose runs copy from the byte name at the position of the unit being produced.</summary>
    private static string DecodeCompact(byte[] header, int bytes, int byteCount, int next, int end) {
        if (next == end) throw Invalid("The legacy RAR compact member name is empty.");
        int high = header[next++] << 8;
        // Codes 0 to 2 cost at least one input byte per unit and runs stay inside the byte name.
        var units = new StringBuilder(end - bytes);
        while (next < end) {
            int control = header[next++];
            for (int shift = 6; shift >= 0 && next < end; shift -= 2) {
                int value = header[next++];
                switch ((control >> shift) & 3) {
                    case 0: units.Append((char)value); break;
                    case 1: units.Append((char)(high | value)); break;
                    case 2: units.Append((char)(value | Operand() << 8)); break;
                    default:
                        bool shifted = (value & 0x80) != 0;
                        int adjustment = shifted ? Operand() : 0, prefix = shifted ? high : 0;
                        int count = (value & 0x7f) + 2;
                        if (count > byteCount - units.Length) throw Invalid("A legacy RAR compact name run passes the end of the byte name.");
                        for (; count > 0; count--)
                            units.Append((char)(prefix | ((header[bytes + units.Length] + adjustment) & 0xff)));
                        break;
                }
            }
        }
        string decoded = units.ToString();
        return FullName(header, bytes, byteCount, decoded) ?? decoded;

        int Operand() => next < end ? header[next++] : throw Invalid("A legacy RAR compact member name is cut off.");
    }

    /// <summary>The compact form can keep only the low 16 bits of a character outside the basic plane, while the byte name
    /// holds the whole character in UTF-8. Returns the byte name when the compact form is exactly that reduction of it.</summary>
    private static string? FullName(byte[] header, int start, int length, string decoded) {
        string name;
        try { name = Utf8.GetString(header, start, length); }
        catch (DecoderFallbackException) { return null; }
        int unit = 0;
        for (int i = 0; i < name.Length; i++, unit++) {
            int low = name[i];
            if (char.IsHighSurrogate(name[i])) low = char.ConvertToUtf32(name[i], name[++i]) & 0xffff;
            if (unit == decoded.Length || decoded[unit] != low) return null;
        }
        return unit == decoded.Length ? name : null;
    }

    private static OfficeInvalidFileException Invalid(string message) => ArchiveCorruption.Create(message);
}
