using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    // The characters of the Symbol font by code, 0x20 to 0x7E and 0xA0 to 0xFE. A space marks a code without one.
    private const string SymbolLow =
        " !∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_‾αβχδεφγηιϕκλμνοπθρστυϖωξψζ{|}∼";
    private const string SymbolHigh =
        "€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…⏐⎯↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪ 〉∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭";

    /// <summary>Decodes text in the code page of the font's character set. A double-byte character takes the advances of both its bytes.</summary>
    private static string DecodeAnsi(byte[] data, int offset, int length, int charset, List<double>? advances = null) {
        if (charset == 2) {
            // Symbol fonts address their glyphs through the private-use range.
            var symbols = new StringBuilder(length);
            for (int index = 0; index < length; index++) symbols.Append((char)(0xF000 + data[offset + index]));
            return symbols.ToString();
        }
        int codePage = CodePageForCharset(charset);
        if (codePage is not (932 or 936 or 949 or 950)) return OfficeLegacySingleByteEncoding.Decode(data, offset, length, codePage);

        Encoding encoding = OfficeCodePages.GetEncoding(codePage);
        var text = new StringBuilder(length);
        var combined = new List<double>();
        for (int index = 0; index < length; index++) {
            byte value = data[offset + index];
            bool lead = value is >= 0x81 and <= 0xFE && (codePage != 932 || value is <= 0x9F or >= 0xE0 and <= 0xFC) && index + 1 < length;
            string character = encoding.GetString(data, offset + index, lead ? 2 : 1);
            text.Append(character);
            if (advances != null && index < advances.Count) {
                combined.Add(advances[index] + (lead && index + 1 < advances.Count ? advances[index + 1] : 0));
                for (int extra = 1; extra < character.Length; extra++) combined.Add(0);
            }
            if (lead) index++;
        }
        if (advances != null) {
            advances.Clear();
            advances.AddRange(combined);
        }
        return text.ToString();
    }

    // The code page of a GDI character set.
    private static int CodePageForCharset(int charset) => charset switch {
        77 => 10000,
        128 => 932,
        129 => 949,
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
        255 => 437,
        _ => 1252
    };

    // A Symbol font reads these characters as its own codes, which stand for other symbols there.
    private static string TextFamily(string face, string text) =>
        face.Length == 0 ? "Arial" :
        face.Equals("Symbol", StringComparison.OrdinalIgnoreCase) && text.IndexOfAny(new[] { '×', '÷', '¬', '©', '®' }) >= 0 ? "Times New Roman" : face;

    /// <summary>Replaces the codes of a symbol font by the characters they stand for, which other fonts have too.</summary>
    private static string ResolveSymbols(string face, string text) {
        bool symbol = face.Equals("Symbol", StringComparison.OrdinalIgnoreCase), extra = face.Equals("MT Extra", StringComparison.OrdinalIgnoreCase);
        if (!symbol && !extra && !OfficeSymbolFontEncoding.IsKnown(face)) return text;
        char[] characters = text.ToCharArray();
        for (int index = 0; index < characters.Length; index++) {
            int code = characters[index] is >= '\uF020' and <= '\uF0FF' ? characters[index] - 0xF000 : characters[index];
            if (symbol) {
                char known = code is >= 0x20 and <= 0x7E ? SymbolLow[code - 0x20] : code is >= 0xA0 and <= 0xFE ? SymbolHigh[code - 0xA0] : ' ';
                if (known != ' ' || code == 0x20) characters[index] = known;
            } else if (extra) {
                characters[index] = code switch {
                    'K' => '…', 'L' => '⋯', 'M' => '⋮', 'O' => '⋱', 'h' => 'ℏ', 'l' => 'ℓ', _ => characters[index]
                };
            } else if (OfficeSymbolFontEncoding.TryGetScalar(face, code, out int scalar) && scalar <= char.MaxValue) {
                characters[index] = (char)scalar;
            }
        }
        return new string(characters);
    }
}
