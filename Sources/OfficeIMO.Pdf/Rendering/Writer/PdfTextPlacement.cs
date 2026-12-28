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
/// <param name="PageScale">
/// How much the page's content is shrunk on the paper, to make room for comments beside it. The grid stays that of the page at
/// full size; positions and font sizes are rounded to the written unit after they are scaled.
/// </param>
/// <param name="PageTop">Where the shrunk page starts below the top of the paper, in points.</param>
/// <param name="RunBlocks">Whether a run is painted in blocks of <see cref="RunBlockLength"/> characters, each of which starts exactly on the grid.</param>
internal sealed record PdfTextPlacement(double Unit, bool WholeAdvances, double WrittenUnit = 0D, double PageWidth = 0D, double PageScale = 1D, double PageTop = 0D, bool RunBlocks = false) {
    /// <summary>The number of characters in a block of a run.</summary>
    internal const int RunBlockLength = 256;
    private const double TwipsPerPoint = 20D;
    private const double LengthsPerPoint = 65536D;
    private const double WrittenStretch = 0.04D * 72D / 25.4D;

    /// <summary>
    /// How much wider glyph advances are measured than the layout has them: the page measures one twip more than it is.
    /// </summary>
    internal double AdvanceScale => PageWidth > 0D ? 1D + 1D / (PageWidth * TwipsPerPoint) : 1D;

    internal double SnapLength(double length) => Math.Max(1D, Math.Round(length / Unit)) * Unit;

    /// <summary>
    /// Returns the size a font of whole steps is written in. A shrunk page takes the largest size of whole written units that is not above it.
    /// </summary>
    internal double GetWrittenFontSize(double painted) => WrittenUnit > 0D && PageScale != 1D
        ? Math.Max(1D, Math.Floor(painted * PageScale / WrittenUnit + 1E-6D)) * WrittenUnit / PageScale : painted;

    /// <summary>
    /// Returns the whole steps a glyph of the given width advances. The device scales the width to 1/64 of a step first, so a
    /// width a hair below one half still rounds up.
    /// </summary>
    internal double GetAdvanceSteps(double width) => Math.Floor(Math.Floor(width / Unit * 64D + 0.5D) / 64D + 0.5D);

    /// <summary>Returns the whole steps the space set between characters adds to a glyph's own, exact halves away from zero.</summary>
    internal double GetSpacingSteps(double spacing) => Math.Round(spacing / Unit, MidpointRounding.AwayFromZero);

    /// <summary>
    /// Returns the steps an advance of whole steps has once it is written. A shrunk page rounds each scaled advance to the written unit
    /// by itself, so a long run ends slightly beside its scaled grid.
    /// </summary>
    internal double GetWrittenSteps(double steps) => WrittenUnit > 0D && PageScale != 1D
        ? GetWrittenDistance(steps, 0D, PageWidth) / PageScale / Unit : steps;

    /// <summary>
    /// Returns the grid line nearest to a position. Word for Windows holds a length in 1/65536 of a point, so what lies halfway
    /// between two lines goes to the lower one for some lengths and to the upper one for others.
    /// </summary>
    internal double GetGridLine(double position) =>
        Math.Floor((WholeAdvances ? Math.Floor(position * LengthsPerPoint + 0.5D + 1E-6D) / LengthsPerPoint : position) / Unit + 0.5D + 1E-6D);

    /// <summary>Returns the column of the left edge of text in Word for Mac: the nearest one, and the lower one from exactly between two.</summary>
    internal double GetEdgeColumn(double x) => Math.Ceiling(x / Unit - 0.5D - 1E-6D);

    /// <summary>
    /// Returns the column of a position across the page. Positions count from the left edge of the page's text column or the table
    /// cell they are in, which is rounded to a column first.
    /// </summary>
    internal double GetColumn(double x, double origin) =>
        WholeAdvances ? GetGridLine(origin) + GetGridLine(x - origin) : GetGridLine(x);

    /// <summary>Returns the size the device gives a page or a font: whole steps.</summary>
    internal double GetDeviceSize(double length) => Math.Max(1D, GetGridLine(length)) * Unit;

    /// <summary>Returns where a vertical grid line is written on a page of the given width, before the page is shrunk.</summary>
    internal double GetX(double gridLine, double pageWidth) => WrittenUnit > 0D ? WriteDigits(GetWrittenDistance(gridLine, 0D, pageWidth)) / PageScale : gridLine * Unit;

    /// <summary>
    /// Returns where a horizontal grid line, counted from the top of the page, is written, measured from the bottom of the
    /// layout's page before that is shrunk. The top edge of the layout's page and the device's page are the same.
    /// </summary>
    internal double GetY(double gridLine, double pageHeight) {
        if (WrittenUnit <= 0D) return pageHeight - gridLine * Unit;
        double devicePage = GetDeviceSize(pageHeight);
        double below = WriteDigits(devicePage - GetWrittenDistance(gridLine, PageTop, pageHeight)) - devicePage;
        return (below + PageTop) / PageScale + pageHeight;
    }

    /// <summary>Returns the horizontal grid line that <see cref="GetY"/> wrote at a position.</summary>
    internal double GetWrittenGridLine(double y, double pageHeight) {
        if (WrittenUnit <= 0D) return GetGridLine(pageHeight - y);
        double line = GetGridLine((((pageHeight - y) * PageScale + PageTop) / GetStretch(pageHeight) - PageTop) / PageScale);
        // The rounding of a written position can reach past the middle between two lines of a shrunk page.
        double distance = Math.Abs(GetY(line, pageHeight) - y);
        if (Math.Abs(GetY(line - 1D, pageHeight) - y) < distance) return line - 1D;
        return Math.Abs(GetY(line + 1D, pageHeight) - y) < distance ? line + 1D : line;
    }

    private double GetStretch(double pageExtent) => 1D + WrittenStretch / GetDeviceSize(pageExtent);

    // The page is written 0.04 mm larger than it is. A position is rounded to a sixteenth of the written unit first and then to a whole one.
    private double GetWrittenDistance(double gridLine, double pageStart, double pageExtent) {
        double position = (pageStart + gridLine * Unit * PageScale) * GetStretch(pageExtent) / WrittenUnit;
        return Math.Floor(Math.Floor(position * 16D + 0.5D + 1E-6D) / 16D + 0.5D) * WrittenUnit;
    }

    // The device writes five significant digits.
    private static double WriteDigits(double position) => Math.Round(position, position >= 1000D ? 1 : position >= 100D ? 2 : 3);
}
