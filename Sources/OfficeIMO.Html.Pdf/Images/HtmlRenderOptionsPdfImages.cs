using OfficeIMO.Html;

namespace OfficeIMO.Html.Pdf;

internal static class HtmlRenderOptionsPdfImages {
    // Scale 1 is 96 DPI for both HTML (CSS pixels) and PDF (points), so it passes through unchanged.
    internal static global::OfficeIMO.Pdf.PdfImageExportOptions ToPdfImageOptions(this HtmlRenderOptions source) =>
        source.CopyImageSettingsTo(new global::OfficeIMO.Pdf.PdfImageExportOptions());

    // The PDF pages match the HTML surfaces one to one, so the resolved HTML selection becomes the PDF selector.
    internal static global::OfficeIMO.Pdf.PdfImageExportOptions ToPdfImageOptions(this HtmlRenderOptions source,
        OfficeImageExportFormat format, IReadOnlyList<int> selection) {
        var options = source.ToPdfImageOptions();
        options.Format = format;
        options.PageSelector = OfficePageSelector.Parse(string.Join(",", selection));
        return options;
    }
}
