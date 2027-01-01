using OfficeIMO.Core.Internal;

namespace OfficeIMO.Reader;

/// <summary>
/// Names the encoding of text that is neither marked nor valid UTF-8. It answers only when the bytes fit one encoding clearly
/// better than the others; otherwise the caller keeps UTF-8 and reports the invalid bytes.
/// </summary>
internal static class ReaderTextEncodingGuess {
    internal const int ProbeBytes = 64 * 1024;

    /// <summary>Letters and signs inside words that only make sense in Windows-1250: l with stroke, a with ogonek, z with dot,
    /// l and t with caron, z with acute, s and z with caron.</summary>
    private static readonly byte[] CentralEuropeanOnly = { 0xB3, 0xB9, 0xBF, 0xBE, 0x9D, 0x9F, 0x9A, 0x9E };
    private const string CentralEuropeanLetters = "8A 8C 8D 8E 8F 9A 9C 9D 9E 9F A3 A5 AA AF B3 B9 BA BC BE BF";
    private const string WesternLetters = "8A 8C 8E 9A 9C 9E 9F";
    // Hyphens, apostrophes, dashes, the ellipsis and the middle dot may stand between two letters.
    private const string JoiningSigns = "85 91 92 96 97 AD B4 B7";
    private static readonly bool[] CentralEuropean = Letters(CentralEuropeanLetters);
    private static readonly bool[] Western = Letters(WesternLetters);

    internal static string Describe(Encoding guessed, string setting) => "The text does not say its encoding and is not UTF-8. It was read as " +
        guessed.WebName + ", which fits its first characters. Set " + setting + " if that is wrong.";

    /// <summary>Returns the first byte that not every encoding reads the same, or -1. UTF-16 has zeros from its start.</summary>
    internal static int FindNonAscii(byte[] bytes, int count) {
        for (int index = 0; index < count; index++) if (bytes[index] is 0 or >= 0x80) return index;
        return -1;
    }

    /// <summary>Guesses from the first bytes outside ASCII of a text, and returns to the position of the stream.</summary>
    internal static Encoding? Guess(Stream stream, CancellationToken cancellationToken) {
        long start = stream.Position;
        var bytes = new byte[(int)Math.Min(ProbeBytes, Math.Max(0, stream.Length - start))];
        try {
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                long position = stream.Position;
                int count = Fill(stream, bytes);
                int first = FindNonAscii(bytes, count);
                if (first >= 0) {
                    if (first >= 4096) {
                        // The sample starts shortly before the first of them.
                        stream.Position = position + (first - 1024) / 2 * 2;
                        count = Fill(stream, bytes);
                    }
                    return Guess(bytes, count, complete: stream.Position >= stream.Length);
                }
                if (count < bytes.Length || count == 0) return null;
            }
        } finally {
            stream.Position = start;
        }
    }

    private static int Fill(Stream stream, byte[] bytes) {
        int count = 0;
        for (int read; count < bytes.Length && (read = stream.Read(bytes, count, bytes.Length - count)) > 0;) count += read;
        return count;
    }

    /// <summary>Guesses from a sample of a text.</summary>
    /// <param name="bytes">The sample.</param>
    /// <param name="count">How many of the bytes are filled.</param>
    /// <param name="complete">Whether the text ends with these bytes.</param>
    internal static Encoding? Guess(byte[] bytes, int count, bool complete) {
        Encoding? utf16 = GuessUtf16(bytes, count), utf32 = GuessUtf32(bytes, count);
        if (utf16 is not null && (utf32 is null || !HoldsControlCharacters(bytes, count, utf16.CodePage == 1201))) return utf16;
        if (utf32 is not null) return utf32;
        int high = 0;
        for (int index = 0; index < count; index++) {
            if (bytes[index] == 0) return null;
            if (bytes[index] >= 0x80) high++;
        }
        if (high == 0 || !HasMostlyInvalidUtf8(bytes, count, complete)) return null;
        if (IsShiftJis(bytes, count, complete)) return CodePagesEncodingProvider.Instance.GetEncoding(932);
        if (IsCyrillic(bytes, count)) return CodePagesEncodingProvider.Instance.GetEncoding(1251);
        return GuessLatin(bytes, count) is int codePage ? CodePagesEncodingProvider.Instance.GetEncoding(codePage) : null;
    }

    /// <summary>Every character in UTF-32 starts with a zero byte and a number below 17, which hardly any text in another encoding does. Lines of one
    /// letter in UTF-16 do.</summary>
    private static Encoding? GuessUtf32(byte[] bytes, int count) {
        if (count < 8) return null;
        bool littleEndian = true, bigEndian = true;
        for (int index = 0; index + 3 < count && (littleEndian || bigEndian); index += 4) {
            if (bytes[index + 3] != 0 || bytes[index + 2] > 16 || (bytes[index] | bytes[index + 1] | bytes[index + 2]) == 0) littleEndian = false;
            if (bytes[index] != 0 || bytes[index + 1] > 16 || (bytes[index + 1] | bytes[index + 2] | bytes[index + 3]) == 0) bigEndian = false;
        }
        return littleEndian == bigEndian ? null : new UTF32Encoding(bigEndian, byteOrderMark: false);
    }

    /// <summary>Latin text in UTF-16 has a zero in every second byte, which no text in another encoding has.</summary>
    private static Encoding? GuessUtf16(byte[] bytes, int count) {
        int pairs = count / 2;
        if (pairs < 4) return null;
        int evenZeros = 0, oddZeros = 0;
        for (int index = 0; index + 1 < count; index += 2) {
            if (bytes[index] == 0) evenZeros++;
            if (bytes[index + 1] == 0) oddZeros++;
        }
        if (oddZeros * 10 >= pairs * 7 && evenZeros == 0) return new UnicodeEncoding(bigEndian: false, byteOrderMark: false);
        if (evenZeros * 10 >= pairs * 7 && oddZeros == 0) return new UnicodeEncoding(bigEndian: true, byteOrderMark: false);
        return null;
    }

    // The number of a rare ideograph in UTF-32 reads as a control character in UTF-16.
    private static bool HoldsControlCharacters(byte[] bytes, int count, bool bigEndian) {
        for (int index = 0; index + 1 < count; index += 2) {
            int value = bigEndian ? bytes[index] << 8 | bytes[index + 1] : bytes[index + 1] << 8 | bytes[index];
            if (value < 0x20 && value is not ('\t' or '\n' or '\f' or '\r')) return true;
        }
        return false;
    }

    // Damaged UTF-8 still holds more intact characters than broken ones.
    private static bool HasMostlyInvalidUtf8(byte[] bytes, int count, bool complete) {
        int valid = 0, invalid = 0;
        for (int index = 0; index < count;) {
            byte lead = bytes[index++];
            if (lead < 0x80) continue;
            int following = lead is >= 0xC2 and <= 0xDF ? 1 : lead is >= 0xE0 and <= 0xEF ? 2 : lead is >= 0xF0 and <= 0xF4 ? 3 : 0;
            int start = index;
            while (following > 0 && index < count && (bytes[index] & 0xC0) == 0x80) { index++; following--; }
            if (following == 0 && index > start) valid++;
            else if (following > 0 && index == count && !complete) break;
            else invalid++;
        }
        return invalid > valid;
    }

    private static bool IsShiftJis(byte[] bytes, int count, bool complete) {
        int pairs = 0, kana = 0, halfWidth = 0;
        for (int index = 0; index < count; index++) {
            byte lead = bytes[index];
            if (lead < 0x80) continue;
            if (lead is >= 0xA1 and <= 0xDF) { halfWidth++; continue; }
            if (lead is not (>= 0x81 and <= 0x9F or >= 0xE0 and <= 0xFC)) return false;
            if (++index == count) {
                if (complete) return false;
                break;
            }
            byte trail = bytes[index];
            if (trail is not (>= 0x40 and <= 0x7E or >= 0x80 and <= 0xFC)) return false;
            pairs++;
            if (lead == 0x82 && trail is >= 0x9F and <= 0xF1 || lead == 0x83 && trail is >= 0x40 and <= 0x96) kana++;
        }
        return pairs >= 4 && kana * 5 >= pairs && halfWidth * 5 <= pairs;
    }

    /// <summary>Cyrillic words consist of high bytes, and ten letters make up most of every language written in them.</summary>
    private static bool IsCyrillic(byte[] bytes, int count) {
        int letters = 0, lower = 0, frequent = 0, latin = 0;
        for (int index = 0; index < count; index++) {
            byte value = bytes[index];
            if (IsAsciiLetter(value)) latin++;
            if (value < 0xC0) continue;
            letters++;
            if (value < 0xE0) continue;
            lower++;
            if (value is 0xE0 or 0xE2 or 0xE5 or 0xE8 or 0xEB or 0xED or 0xEE or 0xF0 or 0xF1 or 0xF2) frequent++;
        }
        int adjacent = 0;
        for (int index = 1; index < count; index++) if (bytes[index] >= 0xC0 && bytes[index - 1] >= 0xC0) adjacent++;
        return letters >= 12 && adjacent * 2 > letters && lower * 3 >= letters * 2 && frequent * 2 >= lower && letters * 10 >= latin;
    }

    private static int? GuessLatin(byte[] bytes, int count) {
        int high = 0, latin = 0, polishOrCzech = 0, turkishOrIcelandic = 0;
        bool fitsCentralEuropean = true, fitsWestern = true;
        for (int index = 0; index < count; index++) {
            byte value = bytes[index];
            if (IsAsciiLetter(value)) latin++;
            if (value < 0x80) continue;
            high++;
            if (value is 0xD0 or 0xDD or 0xDE or 0xF0 or 0xFD or 0xFE) turkishOrIcelandic++;
            if (value is 0x81 or 0x83 or 0x88 or 0x90 or 0x98) fitsCentralEuropean = false;
            if (value is 0x81 or 0x8D or 0x8F or 0x90 or 0x9D) fitsWestern = false;
            bool afterLetter = index > 0 && IsWordByte(bytes[index - 1]);
            bool beforeLetter = index + 1 < count && IsWordByte(bytes[index + 1]);
            bool inside = afterLetter && beforeLetter;
            if (inside && !CentralEuropean[value]) fitsCentralEuropean = false;
            if (inside && !Western[value]) fitsWestern = false;
            if (afterLetter && (beforeLetter || value is 0x9F or 0x9D or 0xBF) && Array.IndexOf(CentralEuropeanOnly, value) >= 0
                || beforeLetter && !afterLetter && value is 0xA3 or 0x8C or 0x8F or 0xAF) polishOrCzech++;
        }
        // Text in these languages is mostly ASCII. Greek, Hebrew, Arabic, Thai and DOS box drawing are not.
        if (high > latin) return null;
        if (fitsCentralEuropean && polishOrCzech > 0) return 1250;
        // Windows-1254 writes Turkish letters where Windows-1252 has Icelandic ones.
        return fitsWestern && polishOrCzech == 0 && turkishOrIcelandic == 0 && HasWesternLetter(bytes, count) ? 1252 : null;
    }

    private static bool HasWesternLetter(byte[] bytes, int count) {
        for (int index = 0; index < count; index++) {
            if (bytes[index] >= 0xC0 && bytes[index] != 0xFF && Western[bytes[index]] &&
                (index > 0 && IsWordByte(bytes[index - 1]) || index + 1 < count && IsWordByte(bytes[index + 1]))) return true;
        }
        return false;
    }

    private static bool IsAsciiLetter(byte value) => (byte)(value | 0x20) is >= (byte)'a' and <= (byte)'z';

    private static bool IsWordByte(byte value) => value >= 0xC0 && value is not (0xD7 or 0xF7) || IsAsciiLetter(value);

    private static bool[] Letters(string values) {
        var result = new bool[256];
        for (int value = 0xC0; value < 256; value++) result[value] = value is not (0xD7 or 0xF7);
        foreach (string value in (values + " " + JoiningSigns).Split(' ')) result[Convert.ToByte(value, 16)] = true;
        return result;
    }
}
