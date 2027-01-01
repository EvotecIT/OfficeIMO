using System.Globalization;
using System.Text;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private readonly record struct NativeCasedTextSegment(string Text, NativeResolvedTextStyle Style);

    /// <summary>Splits text where its case or its characters' scripts change the font.</summary>
    private static IEnumerable<NativeCasedTextSegment> GetNativeCasedTextSegments(string text, NativeResolvedTextStyle style) =>
        SplitNativeScriptSegments(new NativeCasedTextSegment(text, style)).SelectMany(segment => GetNativeCaseSegments(segment.Text, segment.Style));

    private static IEnumerable<NativeCasedTextSegment> GetNativeCaseSegments(string text, NativeResolvedTextStyle style) {
        if (!style.SmallCaps || style.AllCaps || string.IsNullOrEmpty(text)) {
            yield return new NativeCasedTextSegment(style.AllCaps ? text.ToUpperInvariant() : text, style);
            yield break;
        }

        // Word synthesizes small capitals at 80% of the authored size, rounded
        // to a half point. Native Arial/Times controls at 9--30 points distinguish
        // this rule from both an exact scale and an all-capitals transformation.
        double smallSize = Math.Max(0.5D, Math.Round(style.EffectiveFontSize * 1.6D, MidpointRounding.AwayFromZero) / 2D);
        NativeResolvedTextStyle smallStyle = style with {
            FontSize = smallSize, EffectiveFontSize = smallSize, TextSpacing = style.TextSpacing with { LineBoxFontSize = style.EffectiveFontSize }
        };
        var buffer = new StringBuilder();
        bool? currentSmall = null;
        TextElementEnumerator elements = StringInfo.GetTextElementEnumerator(text);
        while (elements.MoveNext()) {
            string element = elements.GetTextElement();
            bool small = CharUnicodeInfo.GetUnicodeCategory(element, 0) == UnicodeCategory.LowercaseLetter ||
                char.IsWhiteSpace(element, 0);
            if (currentSmall.HasValue && currentSmall.Value != small) {
                yield return new NativeCasedTextSegment(buffer.ToString(), currentSmall.Value ? smallStyle : style);
                buffer.Clear();
            }
            currentSmall = small;
            buffer.Append(element.ToUpperInvariant());
        }
        if (buffer.Length > 0)
            yield return new NativeCasedTextSegment(buffer.ToString(), currentSmall == true ? smallStyle : style);
    }

    private static void AddNativeCasedText(PdfCore.PdfParagraph builder, string text, NativeResolvedTextStyle style,
        IReadOnlyList<WordTabStop> tabStops, ref int tabIndex, WordHyperlink? hyperlink = null, NativeBookmarkTargets? bookmarks = null) {
        text = WordPaperText.NormalizeIdentifierBreaksForLayout(text);
        MapNativeSymbolFontText(ref text, ref style, null);
        // Body runs explicitly restore the inherited full size after a reduced
        // segment. Cell runs keep their nullable size for configured typography.
        if (style.SmallCaps && !style.AllCaps)
            style = style with { FontSize = style.FontSize ?? style.EffectiveFontSize };
        foreach (NativeCasedTextSegment segment in GetNativeCasedTextSegments(text, style)) {
            // A segment in another font does not pass that font on to the next one.
            if (segment.Style.ScriptFonts != null) {
                builder.RunDefaults.StandardFont = null;
                builder.RunDefaults.FontFamily = null;
            }
            ApplyNativeTextStyle(builder, segment.Style);
            if (hyperlink != null)
                AddNativeHyperlinkRun(builder, segment.Text, hyperlink, tabStops, ref tabIndex, segment.Style, bookmarks);
            else
                AddNativeRunText(builder, segment.Text, tabStops, ref tabIndex);
        }
    }
}
