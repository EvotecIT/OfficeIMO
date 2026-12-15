using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Commands.Convert;

internal static class PdfEpubOcr {
    internal static PdfEpubOptions CreateOptions(OcrEngineCatalog catalog, IReadOnlyDictionary<string, string>? providerOptions,
        PdfEpubLayout? layout, string? language, string? pages) {
        if (layout == PdfEpubLayout.FixedLayout) throw new ArgumentException("OCR requires automatic or reflowable EPUB layout.");
        if (language != null && string.IsNullOrWhiteSpace(language)) throw new ArgumentException("OCR language cannot be empty.");
        OfficePageSelector? selection = null;
        if (pages != null && !OfficePageSelector.TryParse(pages, out selection))
            throw new ArgumentException("OCR pages must be one-based page numbers or ranges, such as 2,4-6.");

        var options = new PdfEpubOptions {
            Layout = layout ?? PdfEpubLayout.Auto,
            OcrPages = selection,
            OcrEngine = catalog.Create("tesseract-cli", providerOptions)
        };
        options.OcrOptions.Language = language;
        return options;
    }
}
