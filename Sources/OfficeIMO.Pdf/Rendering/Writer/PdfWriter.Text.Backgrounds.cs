namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// The vertical extent of the backgrounds on one line, shared by layout capture and painting. Text painted on a device grid
    /// fills the line's text box from edge to edge for every run, whatever its size; other text gets a padded box around its own font.
    /// </summary>
    private readonly record struct RunBackgroundBand(PaintGrid? Grid, double Bottom, double Top) {
        internal (double X, double Y, double Width, double Height) GetBox(RichSeg segment, double x, double width, double baseline, PdfCreateOptions options, bool pad = true) {
            if (Grid is { } grid) {
                double left = grid.SnapX(x);
                return (left, Bottom, grid.SnapX(x + width) - left, Top - Bottom);
            }
            double size = EffectiveRichFontSize(segment.FontSize, segment.Baseline);
            double padX = pad ? Math.Max(1.4D, size * .14D) : 0D, padY = Math.Max(.45D, size * .05D);
            double ascent = GetAscenderForOptions(segment.Font, segment.NamedFont, size, options);
            double descent = GetDescenderForOptions(segment.Font, segment.NamedFont, size, options);
            double rise = TextRiseForBaseline(segment.FontSize, segment.Baseline) + segment.LineAlignmentRise;
            return (x - padX, baseline + rise - descent - padY, width + 2D * padX, ascent + descent + 2D * padY);
        }
    }

    /// <summary>Resolves the band from the line's unadjusted baseline, as <see cref="AdjustRichLineBaseline"/> takes it, and the line's height.</summary>
    private static RunBackgroundBand GetRunBackgroundBand(double baseline, IReadOnlyList<RichSeg> segments, double lineHeight,
        PdfCreateOptions options, double fontSize, PdfStandardFont? baselineFont) {
        if (PaintGrid.For(options) is not { } grid || segments is not RichLine line) return default;
        double top = grid.PageHeight - baseline - GetAscenderForOptions(baselineFont ?? ChooseNormal(options.DefaultFont), fontSize, options);
        (double topRow, double bottomRow) = line.FontDescent is { } descent
            ? GetTextBoxRows(top, line, descent, grid.Placement)
            : (grid.Placement.GetGridLine(top), grid.Placement.GetGridLine(top + lineHeight));
        return new RunBackgroundBand(grid, grid.Placement.GetY(bottomRow, grid.PageHeight), grid.Placement.GetY(topRow, grid.PageHeight));
    }
}
