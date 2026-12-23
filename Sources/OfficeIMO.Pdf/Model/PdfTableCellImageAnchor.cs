namespace OfficeIMO.Pdf;

/// <summary>
/// The place of a picture anchored to a cell's first paragraph, in points right and down from the cell's content corner.
/// The bottom is where the room ends that vertical alignment keeps for the picture.
/// </summary>
internal readonly record struct PdfTableCellImageAnchor(double X, double Y, double Bottom, bool BehindText, uint ZOrder);
