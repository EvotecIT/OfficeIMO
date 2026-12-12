using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

internal static class HtmlPdfTestOptions {
    /// <summary>Registers a caller-supplied font and makes it the embedded default-text font of the PDF.</summary>
    internal static HtmlPdfExportOptions WithEmbeddedFontFamily(this HtmlPdfExportOptions options, PdfEmbeddedFontFamily family) {
        options.PdfOptions.RegisterNamedFontFamily(family);
        options.PdfOptions.FontFamily = family.FamilyName;
        return options;
    }
}
