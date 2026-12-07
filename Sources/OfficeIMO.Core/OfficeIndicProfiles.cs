namespace OfficeIMO.Drawing;

/// <summary>Modern OpenType script identifiers enabled by the managed Indic shaper.</summary>
internal static class OfficeIndicProfiles {
    private const int ActiveScripts = (1 << ((int)OfficeIndicScript.Devanagari - 1)) |
        (1 << ((int)OfficeIndicScript.Bengali - 1)) | (1 << ((int)OfficeIndicScript.Gurmukhi - 1)) |
        (1 << ((int)OfficeIndicScript.Gujarati - 1)) | (1 << ((int)OfficeIndicScript.Oriya - 1)) |
        (1 << ((int)OfficeIndicScript.Tamil - 1)) | (1 << ((int)OfficeIndicScript.Telugu - 1)) |
        (1 << ((int)OfficeIndicScript.Kannada - 1)) | (1 << ((int)OfficeIndicScript.Malayalam - 1));

    internal static bool IsIndic(int scalar) =>
        scalar >= 0x0900 && (OfficeUnicodeTextData.GetIndicScriptMask(scalar) & ActiveScripts) != 0;

    // Script_Extensions also includes combining signs and punctuation shared by several
    // scripts. A shared character inherits a surrounding script instead of introducing one.
    internal static string? ScriptTag(int scalar) {
        if (scalar < 0x0900) return null;
        return OfficeUnicodeTextData.GetIndicPrimaryScript(scalar) switch {
            OfficeIndicScript.Devanagari => "dev2",
            OfficeIndicScript.Bengali => "bng2",
            OfficeIndicScript.Gurmukhi => "gur2",
            OfficeIndicScript.Gujarati => "gjr2",
            OfficeIndicScript.Oriya => "ory2",
            OfficeIndicScript.Tamil => "tml2",
            OfficeIndicScript.Telugu => "tel2",
            OfficeIndicScript.Kannada => "knd2",
            OfficeIndicScript.Malayalam => "mlm2",
            _ => null
        };
    }

    internal static bool IsActiveTag(string tag) => tag is "dev2" or "bng2" or "gur2" or "gjr2" or "ory2" or "tml2" or "tel2" or "knd2" or "mlm2";

    internal static bool MovesBeforeSubjoined(int scalar, string tag) => tag switch {
        "ory2" => scalar is 0x0B01 or 0x0B3F or 0x0B56,
        "tel2" => scalar is >= 0x0C3E and <= 0x0C42 or >= 0x0C46 and <= 0x0C48
            or >= 0x0C4A and <= 0x0C4C or 0x0C55 or 0x0C56,
        "knd2" => scalar is 0x0CBE or 0x0CBF or 0x0CC1 or 0x0CC2 or 0x0CC6 or 0x0CCC or 0x0CE2 or 0x0CE3,
        _ => false
    };

    // Unicode 17, section 12.8. A joiner selects the Kannada form with the initial RA.
    internal static bool IsKannadaInitialRa(int ra, int joiner, string tag) =>
        tag == "knd2" && ra == 0x0CB0 && joiner == 0x200D;

    // Unicode 17, section 12.7. Modern Telugu requests reph with RA + virama + ZWJ.
    internal static bool IsExplicitReph(int ra, int joiner, string tag) =>
        tag == "tel2" && ra == 0x0C30 && joiner == 0x200D;

    internal static int Ra(string tag) => tag switch { "bng2" => 0x09B0, "gur2" => 0x0A30, "gjr2" => 0x0AB0, "ory2" => 0x0B30, "tml2" => 0x0BB0, "tel2" => 0x0C30, "knd2" => 0x0CB0, "mlm2" => 0x0D30, _ => 0x0930 };
}
