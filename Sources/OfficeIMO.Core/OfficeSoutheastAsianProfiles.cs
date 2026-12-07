namespace OfficeIMO.Drawing;

/// <summary>Script and character classes for horizontal Southeast Asian OpenType shaping.</summary>
internal static class OfficeSoutheastAsianProfiles {
    // Primary Script ranges for Unicode 17.0.0, Scripts.txt.
    internal static string? ScriptTag(int scalar) => scalar switch {
        >= 0x0E01 and <= 0x0E3A or >= 0x0E40 and <= 0x0E5B => "thai",
        >= 0x0E81 and <= 0x0E82 or 0x0E84 or >= 0x0E86 and <= 0x0E8A or >= 0x0E8C and <= 0x0EA3
            or 0x0EA5 or >= 0x0EA7 and <= 0x0EBD or >= 0x0EC0 and <= 0x0EC4 or 0x0EC6
            or >= 0x0EC8 and <= 0x0ECE or >= 0x0ED0 and <= 0x0ED9 or >= 0x0EDC and <= 0x0EDF => "lao ",
        >= 0x1000 => OfficeUnicodeTextData.GetIndicPrimaryScript(scalar) switch {
            OfficeIndicScript.Khmer => "khmr",
            OfficeIndicScript.Myanmar => "mym2",
            _ => null
        },
        _ => null
    };

    internal static bool IsActiveTag(string script) => script is "thai" or "lao ";
    internal static bool IsMainlandSyllableTag(string script) => script is "khmr" or "mym2";
    internal static bool UsesManagedPositioning(string script) =>
        OfficeIndicProfiles.IsActiveTag(script) || IsActiveTag(script) || IsMainlandSyllableTag(script);

    internal static string? LanguageTag(string? primary) => primary switch {
        "th" or "tha" => "THA ",
        "lo" or "lao" => "LAO ",
        "km" or "khm" => "KHM ",
        "my" or "mya" => "BRM ",
        _ => null
    };

    internal static bool IsAboveMark(int scalar) => scalar is 0x0E31 or >= 0x0E34 and <= 0x0E37
        or >= 0x0E47 and <= 0x0E4E or 0x0EB1 or >= 0x0EB4 and <= 0x0EB7 or 0x0EBB or >= 0x0EC8 and <= 0x0ECE;
}
