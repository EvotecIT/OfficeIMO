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

    /// <summary>
    /// The vertical extent of the backgrounds on one line, shared by layout capture and painting. Text painted on a device grid
    /// fills the line's text box from edge to edge for every run, whatever its size; other text gets the box of <see cref="GetRichTextBackgroundBox"/>.
    /// </summary>
    private readonly record struct RunBackgroundBand(IReadOnlyList<RichSeg> Line, PaintGrid? Grid, double Bottom, double Top) {
        internal (double X, double Y, double Width, double Height) GetBox(RichSeg segment, double x, double width, double baseline, PdfCreateOptions options, bool pad = true) {
            if (Grid is { } grid) {
                double left = grid.SnapX(x);
                return (left, Bottom, grid.SnapX(x + width) - left, Top - Bottom);
            }
            var (margin, above, below) = GetRichTextBackgroundBox(Line, segment, options);
            if (!pad) margin = 0D;
            double boxLeft = x - margin, bottom = baseline - below, boxWidth = width + 2D * margin, height = above + below;
            PaintGrid.For(options)?.Align(ref boxLeft, ref bottom, ref boxWidth, ref height);
            return (boxLeft, bottom, boxWidth, height);
        }
    }

    /// <summary>Resolves the band from the line's unadjusted baseline, as <see cref="AdjustRichLineBaseline"/> takes it, and the line's height.</summary>
    private static RunBackgroundBand GetRunBackgroundBand(double baseline, IReadOnlyList<RichSeg> segments, double lineHeight,
        PdfCreateOptions options, double fontSize, PdfStandardFont? baselineFont) {
        if (PaintGrid.For(options) is not { } grid || segments is not RichLine line) return new RunBackgroundBand(segments, null, 0D, 0D);
        double top = grid.PageHeight - baseline - GetAscenderForOptions(baselineFont ?? ChooseNormal(options.DefaultFont), fontSize, options);
        (double topRow, double bottomRow) = line.FontDescent is { } descent
            ? GetTextBoxRows(top, line, descent, grid.Placement)
            : (grid.Placement.GetGridLine(top), grid.Placement.GetGridLine(top + lineHeight));
        return new RunBackgroundBand(line, grid, grid.Placement.GetY(bottomRow, grid.PageHeight), grid.Placement.GetY(topRow, grid.PageHeight));
    }
}
