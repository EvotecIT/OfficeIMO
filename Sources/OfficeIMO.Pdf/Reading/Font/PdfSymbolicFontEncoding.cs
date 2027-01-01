using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Decodes the built-in encodings of the standard Symbol and ZapfDingbats fonts, and of Wingdings, Wingdings 2 and Webdings, to Unicode.</summary>
internal static class PdfSymbolicFontEncoding {
    internal const string Symbol = "SymbolEncoding";
    internal const string ZapfDingbats = "ZapfDingbatsEncoding";
    // Not PDF encoding names: PDF files give text in these fonts by code and leave its meaning to the font.
    internal const string Wingdings = "WingdingsEncoding";
    internal const string Wingdings2 = "Wingdings2Encoding";
    internal const string Webdings = "WebdingsEncoding";

    private static readonly string[] SymbolMap = BuildMap(Symbol);
    private static readonly string[] ZapfDingbatsMap = BuildMap(ZapfDingbats);
    private static readonly string[] WingdingsMap = BuildCodeMap("Wingdings");
    private static readonly string[] Wingdings2Map = BuildCodeMap("Wingdings 2");
    private static readonly string[] WebdingsMap = BuildCodeMap("Webdings");
    private static readonly double[] SymbolWidths = BuildWidths(Symbol);
    private static readonly double[] ZapfDingbatsWidths = BuildWidths(ZapfDingbats);

    // Windows and Office draw these families by character code. The private-use character selects the glyph in their
    // fonts whichever character it stands for; an installed copy keyed by Unicode doesn't have it and takes the text.
    private static readonly Lazy<bool> SymbolFaceUsesCodes = new(static () => HasCodeKeyedFace("Symbol"));
    private static readonly Lazy<bool> WingdingsFaceUsesCodes = new(static () => HasCodeKeyedFace("Wingdings"));
    private static readonly Lazy<bool> Wingdings2FaceUsesCodes = new(static () => HasCodeKeyedFace("Wingdings 2"));
    private static readonly Lazy<bool> WebdingsFaceUsesCodes = new(static () => HasCodeKeyedFace("Webdings"));

    /// <summary>The built-in encoding of a symbol font, by its PostScript name without a subset prefix.</summary>
    internal static string? ForFontName(string name) {
        // A style follows a comma or a hyphen: "Symbol,Bold", "Wingdings-Regular".
        int style = name.IndexOf(',');
        if (style < 0) {
            int hyphen = name.IndexOf('-');
            if (hyphen > 0 && name.Substring(hyphen + 1) is ("Regular" or "Bold" or "Italic" or "BoldItalic")) style = hyphen;
        }
        return (style > 0 ? name.Substring(0, style) : name) switch {
            "Symbol" or "SymbolMT" => Symbol,
            "ZapfDingbats" or "ZapfDingbatsITC" or "ITCZapfDingbats" or "Dingbats" => ZapfDingbats,
            "Wingdings" => Wingdings,
            "Wingdings2" => Wingdings2,
            "Webdings" => Webdings,
            _ => null
        };
    }

    private static readonly char[] FamilyQuotes = { '"', '\'' };

    /// <summary>The built-in encoding of a symbol font that documents name as a family.</summary>
    internal static string? ForFamily(string family) {
        family = family.Trim().Trim(FamilyQuotes);
        return family.Equals("Symbol", StringComparison.OrdinalIgnoreCase) ? Symbol
            : family.Equals("Wingdings", StringComparison.OrdinalIgnoreCase) ? Wingdings
            : family.Equals("Wingdings 2", StringComparison.OrdinalIgnoreCase) ? Wingdings2
            : family.Equals("Webdings", StringComparison.OrdinalIgnoreCase) ? Webdings : null;
    }

    /// <summary>The character a code stands for, or an empty string.</summary>
    internal static string GetCharacter(string encoding, int code) => GetMap(encoding)[code] ?? string.Empty;

    /// <summary>The advance of text in a symbol font that gives no widths, from the metrics of the standard fonts.</summary>
    internal static double SumWidths1000(string encoding, byte[]? bytes) {
        if (bytes == null) return 0D;
        double[]? widths = encoding == Symbol ? SymbolWidths : encoding == ZapfDingbats ? ZapfDingbatsWidths : null;
        if (widths == null) return bytes.Length * 500D;
        double sum = 0D;
        foreach (byte code in bytes) sum += widths[code];
        return sum;
    }

    /// <summary>
    /// The private-use character that selects a code's glyph in the installed Symbol, Wingdings, Wingdings 2 or Webdings font, or null when the
    /// text itself selects it. <paramref name="replacement"/> is the text of the glyph that Differences puts at the code.
    /// </summary>
    internal static string? GetInstalledFaceCharacter(string encoding, byte code, string? replacement) {
        Lazy<bool>? usesCodes = encoding == Symbol ? SymbolFaceUsesCodes : encoding == Wingdings ? WingdingsFaceUsesCodes
            : encoding == Wingdings2 ? Wingdings2FaceUsesCodes : encoding == Webdings ? WebdingsFaceUsesCodes : null;
        if (usesCodes?.Value != true) return null;
        int glyphCode = replacement == null ? code : Array.IndexOf(GetMap(encoding), replacement);
        return glyphCode > 0x20 ? ((char)(0xF000 + glyphCode)).ToString() : null;
    }

    private static bool HasCodeKeyedFace(string family) =>
        OfficeTrueTypeFont.LoadFontFamilyForTextOrNull(family, OfficeFontStyle.Regular, "\uF061", out _) is { } font &&
        font.MatchesFamilyName(family) && font.HasGlyphs("\uF061");

    private static string[] GetMap(string encoding) =>
        encoding == ZapfDingbats ? ZapfDingbatsMap : encoding == Wingdings ? WingdingsMap : encoding == Wingdings2 ? Wingdings2Map : encoding == Webdings ? WebdingsMap : SymbolMap;

    internal static bool IsSymbolicEncoding(string encoding) =>
        encoding is Symbol or ZapfDingbats || IsCodeOnly(encoding);

    /// <summary>Whether the encoding belongs to a font without letters, which PDF has no name for.</summary>
    internal static bool IsCodeOnly(string? encoding) => encoding is Wingdings or Wingdings2 or Webdings;

    internal static string Decode(string encoding, byte[] bytes, int maxOutputCharacters) {
        if (bytes is null || bytes.Length == 0) return string.Empty;
        string[] map = GetMap(encoding);
        long decodedLength = 0L;
        for (int i = 0; i < bytes.Length; i++) {
            decodedLength += map[bytes[i]].Length;
            if (decodedLength > maxOutputCharacters) {
                throw PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxDecodedTextCharacters), maxOutputCharacters, decodedLength);
            }
        }
        if (bytes.Length == 1) return map[bytes[0]];
#if NET8_0_OR_GREATER
        return PdfEncoding.ConcatCodeStrings(map, bytes, (int)decodedLength);
#else
        var builder = new System.Text.StringBuilder((int)decodedLength);
        for (int i = 0; i < bytes.Length; i++) builder.Append(map[bytes[i]]);
        return builder.ToString();
#endif
    }

    private static string[] BuildMap(string encoding) {
        string?[] names = PdfFontEncodingNames.Get(encoding)!;
        var map = new string[256];
        for (int code = 0; code < map.Length; code++) {
            string? name = names[code];
            map[code] = name == null ? string.Empty
                : PdfFontEncodingNames.TryGetSymbolicUnicode(name, out int scalar) ? char.ConvertFromUtf32(scalar)
                : ResourceResolver.TryDecodeStandardGlyphName(name, out string? text) ? text!
                : string.Empty;
        }
        return map;
    }

    private static string[] BuildCodeMap(string family) {
        var map = new string[256];
        for (int code = 0; code < map.Length; code++)
            map[code] = OfficeSymbolFontEncoding.TryGetScalar(family, code, out int scalar) ? char.ConvertFromUtf32(scalar) : string.Empty;
        return map;
    }

    private static double[] BuildWidths(string encoding) {
        string?[] names = PdfFontEncodingNames.Get(encoding)!;
        var widths = new double[256];
        for (int code = 0; code < widths.Length; code++) {
            if (names[code] is string name && PdfStandardFontWidths.TryGetSymbolicWidth1000(encoding == ZapfDingbats, name, out int width))
                widths[code] = width;
        }
        return widths;
    }
}
