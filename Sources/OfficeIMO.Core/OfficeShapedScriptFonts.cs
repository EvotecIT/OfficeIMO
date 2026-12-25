namespace OfficeIMO.Drawing;

/// <summary>
/// Finds installed fonts that can form the syllables of Indic and Southeast Asian scripts. General Unicode fonts
/// have glyphs for some of these scripts, but not always the layout tables that a shaping provider needs.
/// </summary>
internal static class OfficeShapedScriptFonts {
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
        _ => Array.Empty<string>()
    };

    internal static IEnumerable<(string Script, string Text)> EnumerateRuns(string text) {
        int start = 0;
        string? script = null;
        for (int index = 0; index <= text.Length; index++) {
            // All of these scripts are in the Basic Multilingual Plane.
            string? next = index < text.Length
                ? OfficeIndicProfiles.ScriptTag(text[index]) ?? OfficeSoutheastAsianProfiles.ScriptTag(text[index]) : null;
            if (next == script || script != null && index < text.Length && text[index] is '\u200C' or '\u200D') continue;
            if (script != null) yield return (script, text.Substring(start, index - start));
            script = next;
            start = index;
        }
    }

    /// <summary>The script's Unicode blocks, and the shared joiners and signs its text can contain.</summary>
    internal static IEnumerable<OfficeFontUnicodeRange> RangesFor(string script) {
        yield return new OfficeFontUnicodeRange(0x200C, 0x200D);
        switch (script) {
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
