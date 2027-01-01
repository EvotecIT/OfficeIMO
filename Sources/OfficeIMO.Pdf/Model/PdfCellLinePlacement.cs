namespace OfficeIMO.Pdf;

/// <summary>Where the lines of a cell stand beyond its vertical alignment.</summary>
/// <param name="SpreadsLines">Spreads several lines over the height of the cell, the first at the top and the last at the bottom.</param>
/// <param name="Baseline">
/// The distance in points from the bottom of the cell to the baseline of the last line of text at the bottom. Text too high for
/// the cell then ends there and is cut off at the top.
/// </param>
internal readonly record struct PdfCellLinePlacement(bool SpreadsLines, double? Baseline);
