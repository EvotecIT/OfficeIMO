namespace OfficeIMO.Drawing;

/// <summary>Unicode mathematical token presentation shared by format adapters.</summary>
internal static class OfficeMathTextTransform {
    // MathML Core section 4.2 and appendix C.1. This is a scalar mapping, not a
    // font-style request, normalization or a transformation of multi-letter names.
    internal static string MathAuto(string text) {
        ArgumentNullException.ThrowIfNull(text);
        if (text.Length != 1) return text;
        int scalar = text[0];
        int mapped;
        if (scalar >= 'A' && scalar <= 'Z') mapped = scalar + 0x1D3F3;
        else if (scalar >= 'a' && scalar <= 'z') mapped = scalar == 'h' ? 0x210E : scalar + 0x1D3ED;
        else if (scalar >= 0x0391 && scalar <= 0x03A9 && scalar != 0x03A2) mapped = scalar + 0x1D351;
        else if (scalar >= 0x03B1 && scalar <= 0x03C9) mapped = scalar + 0x1D34B;
        else mapped = scalar switch {
            0x0131 => 0x1D6A4,
            0x0237 => 0x1D6A5,
            0x03F4 => 0x1D6F3,
            0x2207 => 0x1D6FB,
            0x2202 => 0x1D715,
            0x03F5 => 0x1D716,
            0x03D1 => 0x1D717,
            0x03F0 => 0x1D718,
            0x03D5 => 0x1D719,
            0x03F1 => 0x1D71A,
            0x03D6 => 0x1D71B,
            _ => scalar
        };
        return mapped == scalar ? text : char.ConvertFromUtf32(mapped);
    }

    /// <summary>The Unicode mathematical letter or digit for a character in a named alphabet, or the character itself when Unicode has none.</summary>
    /// <param name="value">A Basic Multilingual Plane letter, Greek letter or digit.</param>
    /// <param name="alphabet">The alphabet of the letter shapes.</param>
    /// <param name="bold">Whether the bold weight of the alphabet is wanted.</param>
    /// <param name="italic">Whether the slanted form is wanted, for the alphabets that have one.</param>
    internal static string Alphanumeric(char value, OfficeMathAlphabet alphabet, bool bold, bool italic) {
        if (alphabet == OfficeMathAlphabet.Roman && italic && !bold) return MathAuto(value.ToString());
        int scalar = value;
        // The letters Unicode encoded before the mathematical block keep their old code points.
        if (!bold) {
            int early = alphabet switch {
                OfficeMathAlphabet.Script => value switch {
                    'B' => 0x212C, 'E' => 0x2130, 'F' => 0x2131, 'H' => 0x210B, 'I' => 0x2110, 'L' => 0x2112, 'M' => 0x2133,
                    'R' => 0x211B, 'e' => 0x212F, 'g' => 0x210A, 'o' => 0x2134, _ => 0
                },
                OfficeMathAlphabet.Fraktur => value switch {
                    'C' => 0x212D, 'H' => 0x210C, 'I' => 0x2111, 'R' => 0x211C, 'Z' => 0x2128, _ => 0
                },
                _ => 0
            };
            if (early != 0) return char.ConvertFromUtf32(early);
        }
        if (alphabet == OfficeMathAlphabet.DoubleStruck) {
            int early = value switch {
                'C' => 0x2102, 'H' => 0x210D, 'N' => 0x2115, 'P' => 0x2119, 'Q' => 0x211A, 'R' => 0x211D, 'Z' => 0x2124, _ => 0
            };
            if (early != 0) return char.ConvertFromUtf32(early);
        }

        int letters = alphabet switch {
            OfficeMathAlphabet.Script => bold ? 0x1D4D0 : 0x1D49C,
            OfficeMathAlphabet.Fraktur => bold ? 0x1D56C : 0x1D504,
            OfficeMathAlphabet.DoubleStruck => 0x1D538,
            OfficeMathAlphabet.SansSerif => bold ? italic ? 0x1D63C : 0x1D5D4 : italic ? 0x1D608 : 0x1D5A0,
            OfficeMathAlphabet.Monospace => 0x1D670,
            _ => bold ? italic ? 0x1D468 : 0x1D400 : 0
        };
        int greek = alphabet switch {
            OfficeMathAlphabet.Roman when bold => italic ? 0x1D71C : 0x1D6A8,
            OfficeMathAlphabet.SansSerif when bold => italic ? 0x1D790 : 0x1D756,
            _ => 0
        };
        int digits = alphabet switch {
            OfficeMathAlphabet.Roman when bold => 0x1D7CE,
            OfficeMathAlphabet.DoubleStruck => 0x1D7D8,
            OfficeMathAlphabet.SansSerif => bold ? 0x1D7EC : 0x1D7E2,
            OfficeMathAlphabet.Monospace => 0x1D7F6,
            _ => 0
        };
        int mapped = 0;
        if (scalar is >= 'A' and <= 'Z') mapped = letters == 0 ? 0 : letters + scalar - 'A';
        else if (scalar is >= 'a' and <= 'z') mapped = letters == 0 ? 0 : letters + 26 + scalar - 'a';
        else if (scalar is >= 0x0391 and <= 0x03A9 and not 0x03A2) mapped = greek == 0 ? 0 : greek + scalar - 0x0391;
        else if (scalar is >= 0x03B1 and <= 0x03C9) mapped = greek == 0 ? 0 : greek + 26 + scalar - 0x03B1;
        else if (scalar is >= '0' and <= '9') mapped = digits == 0 ? 0 : digits + scalar - '0';
        return mapped == 0 ? value.ToString() : char.ConvertFromUtf32(mapped);
    }
}

/// <summary>The letter shapes mathematical notation distinguishes.</summary>
internal enum OfficeMathAlphabet {
    /// <summary>Serif letters, slanted for variables.</summary>
    Roman = 0,
    /// <summary>Script (calligraphic) letters.</summary>
    Script,
    /// <summary>Fraktur letters.</summary>
    Fraktur,
    /// <summary>Double-struck (blackboard bold) letters.</summary>
    DoubleStruck,
    /// <summary>Sans-serif letters.</summary>
    SansSerif,
    /// <summary>Monospace letters.</summary>
    Monospace
}
