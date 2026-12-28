namespace OfficeIMO.Pdf;

/// <summary>
/// The grid of the device a layout was made for. Painted font sizes, baselines and text rules are whole steps of it.
/// Line breaks and the positions of later content always follow the unrounded layout.
/// </summary>
/// <param name="Unit">The step, in points.</param>
/// <param name="WholeAdvances">Whether every glyph also advances by whole steps; otherwise glyphs keep their layout positions.</param>
/// <param name="WrittenUnit">
/// The finer unit positions are written in, in points, for a device whose page is written slightly larger than it is.
/// Zero writes grid lines where they are.
/// </param>
/// <param name="PageWidth">The width of the page the text is painted on, in points.</param>
internal sealed record PdfTextPlacement(double Unit, bool WholeAdvances, double WrittenUnit = 0D, double PageWidth = 0D) {
    /// <summary>A run is painted in blocks of this many characters, and each block starts exactly on the grid.</summary>
    internal const int RunBlockLength = 256;
    private const double TwipsPerPoint = 20D;
    private const double WrittenStretch = 0.04D * 72D / 25.4D;

    /// <summary>
    /// How much wider glyph advances are measured than the layout has them: the page measures one twip more than it is.
    /// </summary>
    internal double AdvanceScale => PageWidth > 0D ? 1D + 1D / (PageWidth * TwipsPerPoint) : 1D;

    internal double SnapLength(double length) => Math.Max(1D, Math.Round(length / Unit)) * Unit;

    /// <summary>
    /// Returns the whole steps a glyph of the given width advances. The device scales the width to 1/64 of a step first, so a
    /// width a hair below one half still rounds up.
    /// </summary>
    internal double GetAdvanceSteps(double width) => Math.Floor(Math.Floor(width / Unit * 64D + 0.5D) / 64D + 0.5D);

    /// <summary>Returns the whole steps the space set between characters adds to a glyph's own, exact halves away from zero.</summary>
    internal double GetSpacingSteps(double spacing) => Math.Round(spacing / Unit, MidpointRounding.AwayFromZero);

    internal double GetGridLine(double position) => Math.Floor(position / Unit + 0.5D + 1E-6D);

    /// <summary>Returns the column of the left edge of text: the nearest one, and the lower one from exactly between two.</summary>
    internal double GetEdgeColumn(double x) => Math.Ceiling(x / Unit - 0.5D - 1E-6D);

    /// <summary>
    /// Returns the column of a position across the page. Positions count from the left edge of the page's text column or the table
    /// cell they are in, which is rounded to a column first.
    /// </summary>
    internal double GetColumn(double x, double origin) =>
        WholeAdvances ? GetEdgeColumn(origin) + GetGridLine(x - origin) : GetGridLine(x);

    /// <summary>The page size the device has for a layout's page: whole steps.</summary>
    internal double GetPageLength(double length) => Math.Max(1D, GetGridLine(length)) * Unit;

    /// <summary>Returns where a vertical grid line is written on a page of the given width.</summary>
    internal double GetX(double gridLine, double pageWidth) => WrittenUnit > 0D ? WriteDigits(GetWrittenDistance(gridLine, pageWidth)) : gridLine * Unit;

    /// <summary>
    /// Returns where a horizontal grid line, counted from the top of the page, is written, measured from the bottom of the
    /// layout's page. The top edge of the layout's page and the device's page are the same.
    /// </summary>
    internal double GetY(double gridLine, double pageHeight) {
        if (WrittenUnit <= 0D) return pageHeight - gridLine * Unit;
        double devicePage = GetPageLength(pageHeight);
        return WriteDigits(devicePage - GetWrittenDistance(gridLine, pageHeight)) + pageHeight - devicePage;
    }

    // The page is written 0.04 mm larger than it is. A position is rounded to a sixteenth of the written unit first and then to a whole one.
    private double GetWrittenDistance(double gridLine, double pageExtent) {
        double position = gridLine * Unit * (1D + WrittenStretch / GetPageLength(pageExtent)) / WrittenUnit;
        return Math.Floor(Math.Floor(position * 16D + 0.5D + 1E-6D) / 16D + 0.5D) * WrittenUnit;
    }

    // The device writes five significant digits.
    private static double WriteDigits(double position) => Math.Round(position, position >= 1000D ? 1 : position >= 100D ? 2 : 3);
}
