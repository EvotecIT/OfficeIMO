namespace OfficeIMO.Pdf;

/// <summary>
/// The grid of the device a layout was made for. Painted font sizes, baselines and text rules are whole steps of it.
/// Line breaks and the positions of later content always follow the unrounded layout.
/// </summary>
/// <param name="Unit">The step, in points.</param>
/// <param name="Phase">Where glyph origins sit after a grid line, in steps.</param>
/// <param name="WholeAdvances">Whether every glyph also advances by whole steps; otherwise glyphs keep their layout positions.</param>
internal sealed record PdfTextPlacement(double Unit, double Phase, bool WholeAdvances) {
    internal double SnapLength(double length) => Math.Max(1D, Math.Round(length / Unit)) * Unit;

    internal double GetGridLine(double position) => Math.Round(position / Unit - Phase);

    internal double GetPosition(double gridLine) => (gridLine + Phase) * Unit;
}
