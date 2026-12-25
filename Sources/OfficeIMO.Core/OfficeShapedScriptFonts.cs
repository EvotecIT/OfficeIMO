namespace OfficeIMO.Drawing;

/// <summary>
/// Finds installed fonts that can form the syllables of Indic and Southeast Asian scripts. General Unicode fonts
/// have glyphs for some of these scripts, but not always the layout tables that a shaping provider needs. Keycap
/// sequences take the same route, since the digit and the key around it must come from one font.
/// </summary>
internal static class OfficeShapedScriptFonts {
    private const string Keycap = "keycap";
    private static readonly string[] BlockOrder = { "dev2", "bng2", "gur2", "gjr2", "ory2", "tml2", "tel2", "knd2", "mlm2" };

    // Windows, macOS and common Linux families, in that order. A family that is not installed costs one lookup.
    internal static string[] InstalledFamiliesFor(string script) => script switch {
        "dev2" => new[] { "Nirmala UI", "Devanagari Sangam MN", "Noto Sans Devanagari", "Lohit Devanagari" },
        "bng2" => new[] { "Nirmala UI", "Bangla Sangam MN", "Noto Sans Bengali", "Lohit Bengali" },
        "gur2" => new[] { "Nirmala UI", "Gurmukhi Sangam MN", "Noto Sans Gurmukhi", "Lohit Gurmukhi" },
        "gjr2" => new[] { "Nirmala UI", "Gujarati Sangam MN", "Noto Sans Gujarati", "Lohit Gujarati" },
        "ory2" => new[] { "Nirmala UI", "Oriya Sangam MN", "Noto Sans Oriya", "Lohit Odia" },
        "tml2" => new[] { "Nirmala UI", "Tamil Sangam MN", "Tamil MN", "Noto Sans Tamil", "Lohit Tamil" },
        "tel2" => new[] { "Nirmala UI", "Telugu Sangam MN", "Noto Sans Telugu", "Lohit Telugu" },
        "knd2" => new[] { "Nirmala UI", "Kannada Sangam MN", "Noto Sans Kannada", "Lohit Kannada" },
        "mlm2" => new[] { "Nirmala UI", "Malayalam Sangam MN", "Noto Sans Malayalam", "Lohit Malayalam" },
        "sinh" => new[] { "Nirmala UI", "Sinhala Sangam MN", "Noto Sans Sinhala", "LKLUG" },
        // Thonburi and the other Thai fonts of macOS position marks only through Apple's own layout tables.
        "thai" => new[] { "Leelawadee UI", "Tahoma", "Noto Sans Thai", "Loma" },
        "lao " => new[] { "Leelawadee UI", "Lao Sangam MN", "Noto Sans Lao", "Phetsarath OT" },
        "khmr" => new[] { "Leelawadee UI", "Khmer Sangam MN", "Khmer UI", "Noto Sans Khmer", "Khmer OS" },
        "mym2" => new[] { "Myanmar Text", "Myanmar Sangam MN", "Noto Sans Myanmar", "Padauk" },
        Keycap => new[] { "Segoe UI Emoji", "Segoe UI Symbol", "Lucida Grande", "Noto Color Emoji", "DejaVu Sans" },
        _ => Array.Empty<string>()
    };

    internal static IEnumerable<(string Script, string Text)> EnumerateRuns(string text) {
        int start = 0;
        string? script = null;
        for (int index = 0; index <= text.Length; index++) {
            // All of these scripts are in the Basic Multilingual Plane.
            string? next = index < text.Length
                ? OfficeIndicProfiles.ScriptTag(text[index]) ?? OfficeSoutheastAsianProfiles.ScriptTag(text[index])
                    ?? (IsInKeycapSequence(text, index) ? Keycap : null) : null;
            if (next == script || script != null && index < text.Length && text[index] is '\u200C' or '\u200D') continue;
            if (script != null) yield return (script, text.Substring(start, index - start));
            script = next;
            start = index;
        }
    }

    // UTS #51: a digit, # or *, usually the emoji variation selector, then the combining enclosing keycap.
    private static bool IsInKeycapSequence(string text, int index) {
        const char Selector = '\uFE0F', Enclosing = '\u20E3';
        char At(int position) => position >= 0 && position < text.Length ? text[position] : '\0';
        static bool IsBase(char value) => value is >= '0' and <= '9' or '#' or '*';
        char current = text[index];
        if (IsBase(current)) return At(index + 1) == Enclosing || At(index + 1) == Selector && At(index + 2) == Enclosing;
        if (current == Selector) return At(index + 1) == Enclosing && IsBase(At(index - 1));
        return current == Enclosing && (IsBase(At(index - 1)) || At(index - 1) == Selector && IsBase(At(index - 2)));
    }

    /// <summary>The script's Unicode blocks, and the shared joiners and signs its text can contain.</summary>
    internal static IEnumerable<OfficeFontUnicodeRange> RangesFor(string script) {
        yield return new OfficeFontUnicodeRange(0x200C, 0x200D);
        switch (script) {
            case Keycap:
                yield return new OfficeFontUnicodeRange('#', '#');
                yield return new OfficeFontUnicodeRange('*', '*');
                yield return new OfficeFontUnicodeRange('0', '9');
                yield return new OfficeFontUnicodeRange(0x20E3, 0x20E3);
                yield return new OfficeFontUnicodeRange(0xFE0F, 0xFE0F);
                yield break;
            case "thai": yield return new OfficeFontUnicodeRange(0x0E00, 0x0E7F); yield break;
            case "lao ": yield return new OfficeFontUnicodeRange(0x0E80, 0x0EFF); yield break;
            case "sinh": yield return new OfficeFontUnicodeRange(0x0D80, 0x0DFF); yield break;
            case "khmr":
                yield return new OfficeFontUnicodeRange(0x1780, 0x17FF);
                yield return new OfficeFontUnicodeRange(0x19E0, 0x19FF);
                yield break;
            case "mym2":
                yield return new OfficeFontUnicodeRange(0x1000, 0x109F);
                yield return new OfficeFontUnicodeRange(0xA9E0, 0xA9FF);
                yield return new OfficeFontUnicodeRange(0xAA60, 0xAA7F);
                yield break;
        }
        int block = 0x0900 + 0x80 * Array.IndexOf(BlockOrder, script);
        yield return new OfficeFontUnicodeRange(block, block + 0x7F);
        yield return new OfficeFontUnicodeRange(0x0964, 0x0965);
        yield return new OfficeFontUnicodeRange(0x1CD0, 0x1CFF);
        if (script == "dev2") yield return new OfficeFontUnicodeRange(0xA8E0, 0xA8FF);
    }

    internal static bool CanShape(string family, string text, IOfficeTextShapingProvider? provider, string? language,
        int maximumDecodedBytes, long maximumFontBytes, CancellationToken cancellationToken) {
        // A trial collection keeps a rejected face out of the document's fonts.
        var trial = new OfficeFontFaceCollection();
        if (!trial.TryAddInstalledFamily(family, OfficeFontFaceDescriptor.Regular, maximumDecodedBytes, cancellationToken,
                out _, out _, maximumFontBytes)
            || !trial.TryResolveFaceForText(text, family, out OfficeFontFace? face)
            || face?.Program is not IOfficeFontProgram program) return false;
        return (provider ?? OfficeManagedTextShapingProvider.Instance).ShapeText(new OfficeTextShapingRequest(text, program.DisplayName ?? family,
            program is OfficeTrueTypeFont trueType ? trueType.FontDataForShaping : program.GetFontDataForShaping(), program.IsOpenTypeCff,
            program.UnitsPerEm, OfficeTextDirection.LeftToRight, language, program.CollectionIndex,
            (program as IOfficeVariableFontProgram)?.VariationCoordinatesForShaping, cancellationToken: cancellationToken)) != null;
    }
}
