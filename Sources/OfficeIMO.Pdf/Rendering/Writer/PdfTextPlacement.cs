namespace OfficeIMO.Pdf;

/// <summary>
/// The grid of the device a layout was made for. Painted font sizes, baselines and text rules are whole steps of it.
/// Line breaks and the positions of later content always follow the unrounded layout.
/// </summary>
/// <param name="Unit">The step, in points.</param>
/// <param name="WholeAdvances">Whether every glyph also advances by whole steps; otherwise glyphs keep their layout positions.</param>
/// <param name="WrittenUnit">
/// The finer unit positions are written in, in points, for a device whose page is written one step larger than it is.
/// Zero writes grid lines where they are.
/// </param>
/// <param name="PageWidth">The width of the page the text is painted on, in points.</param>
internal sealed record PdfTextPlacement(double Unit, bool WholeAdvances, double WrittenUnit = 0D, double PageWidth = 0D) {
    private const double TwipsPerPoint = 20D;

    /// <summary>
    /// How much wider glyph advances are measured than the layout has them: the page measures one twip more than it is.
    /// </summary>
    internal double AdvanceScale => PageWidth > 0D ? 1D + 1D / (PageWidth * TwipsPerPoint) : 1D;

    internal double SnapLength(double length) => Math.Max(1D, Math.Round(length / Unit)) * Unit;

    internal double GetGridLine(double position) => Math.Floor(position / Unit + 0.5D + 1E-6D);

    /// <summary>Returns where a vertical grid line is written on a page of the given width.</summary>
    internal double GetX(double gridLine, double pageWidth) => WrittenUnit > 0D ? GetWritten(gridLine, pageWidth) : gridLine * Unit;

    /// <summary>
    /// Returns where a horizontal grid line, counted from the top of the page, is written, measured from its bottom. A page
    /// written larger than it is keeps its bottom line, so its first line is at the very top.
    /// </summary>
    internal double GetY(double gridLine, double pageHeight) =>
        WrittenUnit > 0D ? GetWritten(Math.Round(pageHeight / Unit) - 1D - gridLine, pageHeight) : pageHeight - gridLine * Unit;

    private double GetWritten(double gridLine, double pageExtent) {
        double position = Math.Floor(gridLine * Unit * (1D + (pageExtent > 0D ? Unit / pageExtent : 0D)) / WrittenUnit + 0.5D + 1E-6D) * WrittenUnit;
        // The device writes five significant digits.
        return Math.Round(position, position >= 1000D ? 1 : position >= 100D ? 2 : 3);
    }
}
