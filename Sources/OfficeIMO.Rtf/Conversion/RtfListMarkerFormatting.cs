using OfficeIMO.Drawing;

namespace OfficeIMO.Rtf;

/// <summary>Resolves how a list marker looks, for converters that write the marker as text.</summary>
internal static class RtfListMarkerFormatting {
    /// <summary>
    /// The marker with its own formatting over the paragraph's. Bullets coded for a symbol font become the Unicode
    /// character they show, in the paragraph's font.
    /// </summary>
    internal static RtfRun Resolve(RtfDocument document, RtfParagraph paragraph, RtfListMarker marker, RtfRun paragraphFormat) {
        RtfRun level = marker.Formatting.Level.MarkerFormat;
        int? fontId = level.FontId;
        if (!marker.Formatting.IsDefined && paragraph.ListText != null)
            fontId = paragraph.ListText.Inlines.OfType<RtfRun>().FirstOrDefault(static run => run.Text.Trim().Length > 0)?.FontId ?? fontId;
        string? family = fontId.HasValue ? document.Fonts.FirstOrDefault(font => font.Id == fontId.Value)?.Name : null;
        (string text, bool useTextFont) = OfficeTextListMarkerNormalizer.Normalize(marker.Text, family);
        RtfCapsStyle caps = level.CapsStyle == RtfCapsStyle.None ? paragraphFormat.CapsStyle : level.CapsStyle;
        if (caps == RtfCapsStyle.Caps) text = text.ToUpperInvariant();
        return new RtfRun(text) {
            FontId = useTextFont || !fontId.HasValue ? paragraphFormat.FontId : fontId,
            FontSize = level.FontSize ?? paragraphFormat.FontSize,
            ForegroundColorIndex = level.ForegroundColorIndex ?? paragraphFormat.ForegroundColorIndex,
            HighlightColorIndex = level.HighlightColorIndex,
            Bold = level.DirectBold ?? paragraphFormat.Bold,
            Italic = level.DirectItalic ?? paragraphFormat.Italic,
            UnderlineStyle = level.DirectUnderlineStyle ?? OfficeTextDecorationStyle.None,
            StrikethroughStyle = level.StrikethroughStyle,
            CapsStyle = caps == RtfCapsStyle.SmallCaps ? caps : RtfCapsStyle.None
        };
    }
}
