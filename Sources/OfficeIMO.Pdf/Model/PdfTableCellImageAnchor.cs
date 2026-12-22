namespace OfficeIMO.Pdf;

/// <summary>The place of a picture anchored to a cell's first paragraph, in points right and down from the cell's content corner.</summary>
internal readonly record struct PdfTableCellImageAnchor(double X, double Y, bool BehindText, uint ZOrder);
