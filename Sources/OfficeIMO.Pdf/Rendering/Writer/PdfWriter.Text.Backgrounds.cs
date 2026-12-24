namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    // The box a run's background fills around its baseline. Lines boxed by their fonts' line metrics, as word processors
    // lay them out, are filled over the whole line, without the space line spacing adds; other text gets a small margin.
    private static (double Horizontal, double Above, double Below) GetRichTextBackgroundBox(IReadOnlyList<RichSeg> line, RichSeg segment, PdfCreateOptions options) {
        double size = EffectiveRichFontSize(segment.FontSize, segment.Baseline);
        var (above, below) = GetRichLineBand(line, segment, size, options);
        if (line is RichLine { FontDescent: not null }) return (0D, above, below);
        double margin = Math.Max(.45D, size * .05D);
        return (Math.Max(1.4D, size * .14D), above + margin, below + margin);
    }

    // How far a line reaches above and below its baseline: its fonts' line box where the line has one, else the segment's own glyphs.
    private static (double Above, double Below) GetRichLineBand(IReadOnlyList<RichSeg> line, RichSeg segment, double size, PdfCreateOptions options) {
        if (line is RichLine { FontDescent: { } descent } box) return (box.BaselineOffset, descent);
        double rise = TextRiseForBaseline(segment.FontSize, segment.Baseline) + segment.LineAlignmentRise;
        return (GetAscenderForOptions(segment.Font, segment.NamedFont, size, options) + rise,
            GetDescenderForOptions(segment.Font, segment.NamedFont, size, options) - rise);
    }
}
