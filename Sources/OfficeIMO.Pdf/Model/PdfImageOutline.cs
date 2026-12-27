using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>The line drawn around a picture, with its width in points.</summary>
internal sealed record PdfImageOutline(global::OfficeIMO.OfficeColor Color, double Width, OfficeStrokeDashStyle DashStyle, bool Mitered);
