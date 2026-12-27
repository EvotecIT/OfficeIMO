namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private static readonly string[] SvgHanFallbacks = { "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", "Noto Sans CJK SC", "Noto Sans SC", "Source Han Sans SC", "WenQuanYi Micro Hei", "SimSun", "Arial Unicode MS" };
    private static readonly string[] SvgKanaFallbacks = { "Hiragino Sans", "Yu Gothic", "Meiryo", "MS Gothic", "Noto Sans CJK JP", "Noto Sans JP", "Arial Unicode MS" };
    private static readonly string[] SvgHangulFallbacks = { "Apple SD Gothic Neo", "Malgun Gothic", "Noto Sans CJK KR", "Noto Sans KR", "NanumGothic", "Arial Unicode MS" };
    private static readonly string[] SvgOtherFallbacks = { "Arial Unicode MS", "Segoe UI Symbol", "Apple Symbols", "Nirmala UI", "Leelawadee UI", "Kohinoor Devanagari", "Thonburi", "Noto Sans Symbols 2", "Noto Sans Symbols", "Noto Sans Devanagari", "Noto Sans Thai", "DejaVu Sans", "Segoe UI Emoji" };

    private readonly struct SvgCoveredText {
        internal SvgCoveredText(string text, string fontFamily) {
            Text = text;
            FontFamily = fontFamily;
        }

        internal string Text { get; }
        internal string FontFamily { get; }
    }

    /// <summary>
    /// Gives characters that the requested fonts do not have an installed font for their script, as browsers do.
    /// Latin, Greek, Cyrillic, Hebrew and Arabic text stays with the requested fonts and is not looked up.
    /// </summary>
    private static IReadOnlyList<SvgCoveredText> SplitSvgTextByFontCoverage(
        string text,
        in SvgPaintContext style,
        OfficeFontFaceCollection fonts,
        SvgElementReferenceRegistry references) {
        bool lookup = false, kana = false;
        foreach (char character in text) {
            lookup |= NeedsSvgFontLookup(character);
            kana |= character is >= '\u3040' and <= '\u30ff';
        }
        if (!lookup) return new[] { new SvgCoveredText(text, style.FontFamily) };
        var result = new List<SvgCoveredText>();
        string? current = null;
        int start = 0, position = 0;
        foreach (string element in OfficeTextElements.Enumerate(text)) {
            string family = style.FontFamily;
            if (NeedsSvgFontLookup(element[0])) {
                var key = (style.FontFamily, style.FontFace, element, kana);
                if (!references.FontCoverage.TryGetValue(key, out string? fallback)) {
                    references.CancellationToken.ThrowIfCancellationRequested();
                    fallback = FindSvgFallbackFamily(element, style.FontFamily, style.FontFace, fonts, kana);
                    references.FontCoverage[key] = fallback;
                }
                if (fallback != null) family = fallback + ", " + style.FontFamily;
            } else if (current != null && string.IsNullOrWhiteSpace(element)) {
                family = current;
            }
            if (current != null && !string.Equals(current, family, StringComparison.Ordinal)) {
                result.Add(new SvgCoveredText(text.Substring(start, position - start), current));
                start = position;
            }
            current = family;
            position += element.Length;
        }
        result.Add(new SvgCoveredText(text.Substring(start), current ?? style.FontFamily));
        return result;
    }

    private static bool NeedsSvgFontLookup(char character) =>
        character >= '\u0900' && character is not (>= '\u1e00' and <= '\u215f') and not (>= '\ufb1d' and <= '\ufeff');

    private static string? FindSvgFallbackFamily(string element, string family, OfficeFontFaceDescriptor face, OfficeFontFaceCollection fonts, bool kana) {
        if (fonts.ResolveForText(element, family, face, 16D, out _) != null ||
            OfficeTrueTypeFont.LoadFontFamilyForTextOrNull(family, face, element, out _) != null) return null;
        char first = element[0];
        string[] candidates = first switch {
            >= '\u1100' and <= '\u11ff' or >= '\u3130' and <= '\u318f' or >= '\uac00' and <= '\ud7ff' => SvgHangulFallbacks,
            >= '\u3040' and <= '\u30ff' => SvgKanaFallbacks,
            >= '\u2e80' and <= '\u9fff' or >= '\uf900' and <= '\ufaff' or >= '\uff00' and <= '\uffef' => kana ? SvgKanaFallbacks : SvgHanFallbacks,
            _ => SvgOtherFallbacks
        };
        foreach (string candidate in candidates) {
            if (OfficeTrueTypeFont.LoadFontFamilyForTextOrNull(candidate, face, element, out _) != null) return candidate;
        }
        // No installed font has the character. A run of its own keeps the text around it in the requested font.
        return candidates[0];
    }
}
