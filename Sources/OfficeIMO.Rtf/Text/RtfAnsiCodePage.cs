using System.Collections.Concurrent;

namespace OfficeIMO.Rtf;

internal static partial class RtfAnsiCodePage {
    public const int MacRomanCodePage = 10000;
    public const int IbmPcCodePage = 437;
    public const int IbmPcaCodePage = 850;
    public const int DefaultWindowsCodePage = 1252;

    static RtfAnsiCodePage() {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    public static bool IsSupported(int codePage) =>
        codePage == IbmPcCodePage ||
        codePage == IbmPcaCodePage ||
        codePage == 874 ||
        IsDoubleByteCodePage(codePage) ||
        codePage == MacRomanCodePage ||
        (codePage >= 1250 && codePage <= 1258) ||
        GetPlatformSingleByteTable(codePage) != null;

    public static int GetDefaultCodePage(RtfDocumentCharacterSet? characterSet) {
        return characterSet switch {
            RtfDocumentCharacterSet.Mac => MacRomanCodePage,
            RtfDocumentCharacterSet.Pc => IbmPcCodePage,
            RtfDocumentCharacterSet.Pca => IbmPcaCodePage,
            _ => DefaultWindowsCodePage
        };
    }

    public static int? GetCodePageForCharset(int? charset) {
        return charset switch {
            77 => MacRomanCodePage,
            128 => 932,
            129 => 949,
            130 => 1361,
            134 => 936,
            136 => 950,
            161 => 1253,
            162 => 1254,
            163 => 1258,
            177 => 1255,
            178 => 1256,
            186 => 1257,
            204 => 1251,
            222 => 874,
            238 => 1250,
            254 => IbmPcCodePage,
            255 => IbmPcCodePage,
            _ => null
        };
    }

    private static readonly ConcurrentDictionary<int, Encoding?> Encodings = new();

    /// <summary>Appends the decoded form of a run of source characters without materializing the run.</summary>
    public static void AppendDecodedText(StringBuilder builder, int codePage, string text, int start, int length) {
        if (length <= 0) return;

        if (IsDoubleByteCodePage(codePage)) {
            // Text parsed from a string can already hold Unicode characters; only byte-valued runs are code-page bytes.
            int runEnd = start + length;
            int index = start;
            while (index < runEnd) {
                if (text[index] > byte.MaxValue) {
                    builder.Append(text[index++]);
                    continue;
                }

                int runStart = index;
                while (index < runEnd && text[index] <= byte.MaxValue) index++;
                var bytes = new byte[index - runStart];
                for (int offset = 0; offset < bytes.Length; offset++) bytes[offset] = (byte)text[runStart + offset];
                builder.Append(DecodeBytes(codePage, bytes));
            }

            return;
        }

        int end = start + length;
        for (int index = start; index < end; index++) {
            char ch = text[index];
            if (ch > byte.MaxValue) {
                builder.Append(ch);
                continue;
            }

            int mapped = MapSingleByte(codePage, ch);
            if (mapped <= char.MaxValue && !char.IsSurrogate((char)mapped)) {
                builder.Append((char)mapped);
            } else {
                builder.Append(char.ConvertFromUtf32(mapped));
            }
        }
    }

    /// <summary>Returns true when every character of a single-byte run decodes to itself.</summary>
    public static bool DecodesToItself(int codePage, string text) {
        if (IsDoubleByteCodePage(codePage)) return false;

        foreach (char ch in text) {
            if (ch <= byte.MaxValue && MapSingleByte(codePage, ch) != ch) {
                return false;
            }
        }

        return true;
    }

    public static string DecodeByte(int codePage, int value) {
        if (IsDoubleByteCodePage(codePage)) {
            return DecodeBytes(codePage, new[] { (byte)(value & 0xFF) });
        }

        return char.ConvertFromUtf32(MapSingleByte(codePage, value));
    }

    private static int MapSingleByte(int codePage, int value) {
        int b = value & 0xFF;
        return codePage switch {
            IbmPcCodePage => DecodeIbmPc437(b),
            IbmPcaCodePage => DecodeIbmPc850(b),
            874 => DecodeWindows874(b),
            1250 => DecodeWindows1250(b),
            1251 => DecodeWindows1251(b),
            1252 => DecodeWindows1252(b),
            1253 => DecodeWindows1253(b),
            1254 => DecodeWindows1254(b),
            1255 => DecodeWindows1255(b),
            1256 => DecodeWindows1256(b),
            1257 => DecodeWindows1257(b),
            1258 => DecodeWindows1258(b),
            MacRomanCodePage => DecodeMacRoman(b),
            _ => GetPlatformSingleByteTable(codePage) is char[] table ? table[b] : DecodeWindows1252(b)
        };
    }

    private static readonly ConcurrentDictionary<int, char[]?> SingleByteTables = new();

    // Pages the platform lacks are remembered so their failed lookup runs once, not once per character. One bit per
    // possible page (8 KB in all) covers every number a document can name, so the memory is fixed and nothing is evicted.
    private const int MaxPlatformCodePage = 65000;
    private static readonly int[] UnavailableSingleByteTables = new int[(MaxPlatformCodePage + 31) / 32];

    private static bool IsKnownUnavailable(int codePage) =>
        (Volatile.Read(ref UnavailableSingleByteTables[codePage >> 5]) & (1 << (codePage & 31))) != 0;

    private static void MarkUnavailable(int codePage) {
        ref int word = ref UnavailableSingleByteTables[codePage >> 5];
        int bit = 1 << (codePage & 31);
        int current;
        do {
            current = Volatile.Read(ref word);
            if ((current & bit) != 0) return;
        } while (Interlocked.CompareExchange(ref word, current | bit, current) != current);
    }

    // Other single-byte pages (866, KOI8-R and KOI8-U, ISO-8859-x, Mac Cyrillic and Central European) come from the
    // platform's code-page provider. Only available pages are cached, so untrusted code page numbers cannot grow it.
    private static char[]? GetPlatformSingleByteTable(int codePage) {
        if (SingleByteTables.TryGetValue(codePage, out char[]? cached)) return cached;
        if (codePage is <= 0 or >= MaxPlatformCodePage || IsKnownUnavailable(codePage)) return null;
        Encoding? encoding = TryCreateEncoding(codePage);
        if (encoding == null || !encoding.IsSingleByte) {
            MarkUnavailable(codePage);
            return null;
        }
        var bytes = new byte[256];
        for (int index = 0; index < bytes.Length; index++) bytes[index] = (byte)index;
        char[] table = encoding.GetChars(bytes);
        return table.Length == 256 ? SingleByteTables.GetOrAdd(codePage, table) : null;
    }

    public static bool IsDoubleByteCodePage(int codePage) =>
        codePage == 932 || codePage == 936 || codePage == 949 || codePage == 950 || codePage == 1361;

    public static bool IsLeadByte(int codePage, int value) {
        int b = value & 0xFF;
        if (codePage == 932) {
            return (b >= 0x81 && b <= 0x9F) || (b >= 0xE0 && b <= 0xFC);
        }

        if (codePage == 1361) {
            // Hangul syllables, then the symbol and Hanja rows.
            return b >= 0x84 && b <= 0xD3 || b >= 0xD8 && b <= 0xDE || b >= 0xE0 && b <= 0xF9;
        }

        return (codePage == 936 || codePage == 949 || codePage == 950) && b >= 0x81 && b <= 0xFE;
    }

    public static string DecodeBytes(int codePage, byte[] bytes) {
        ArgumentNullException.ThrowIfNull(bytes);
        // GetEncoding with explicit fallbacks clones the encoding on every call; decoding is thread-safe, so share one.
        // Only available pages are cached, so code page numbers from untrusted documents cannot grow the cache.
        if (!Encodings.TryGetValue(codePage, out Encoding? encoding)) {
            encoding = TryCreateEncoding(codePage);
            if (encoding != null) encoding = Encodings.GetOrAdd(codePage, encoding);
        }
        if (encoding != null) return encoding.GetString(bytes);

        // A code page the platform does not provide decodes like the single-byte default, Windows-1252.
        var builder = new StringBuilder(bytes.Length);
        foreach (byte value in bytes) builder.Append((char)DecodeWindows1252(value));
        return builder.ToString();
    }

    private static Encoding? TryCreateEncoding(int codePage) {
        try {
            return Encoding.GetEncoding(codePage, EncoderFallback.ReplacementFallback, DecoderFallback.ReplacementFallback);
        } catch (ArgumentException) {
            return null;
        } catch (NotSupportedException) {
            return null;
        }
    }
}
