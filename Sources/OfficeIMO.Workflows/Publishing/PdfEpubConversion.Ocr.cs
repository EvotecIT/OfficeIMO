using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;

namespace OfficeIMO.Workflows;

internal static partial class PdfEpubConversion {
    private static async Task<(PdfDocumentReadResult Document, int[] MissingTextPages)> ReadReflowPagesAsync(
        PdfDocument document, PdfLoadOptions load, int[] selected, PdfEpubOptions options, string sourceName,
        List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        int[] uniquePages = selected.Distinct().ToArray();
        PdfLoadOptions uniqueLoad = load.PageSelection == null ? load :
            PdfLoadOptions.WithPageSelection(load, PdfPageSelection.From(uniquePages));
        PdfDocumentReadResult logical = document.Read(uniqueLoad, token);
        int[] needsOcr = logical.Pages.Where(page => !HasBodyText(page)).Select(page => page.PageNumber).ToArray();
        var eligible = options.OcrPages?.Ranges;
        int[] requested = eligible == null ? needsOcr : needsOcr.Where(page =>
            eligible.Any(range => page >= range.FirstPage && page <= range.LastPage)).ToArray();
        if (requested.Length > 0 && options.OcrEngine is { } engine) {
            var settings = new PdfOcrMergeOptions {
                ReadOptions = uniqueLoad,
                Language = options.OcrLanguage,
                SourceName = sourceName,
                ReconstructLayout = true,
                Dpi = options.OcrDpi,
                MaxPages = options.MaximumPages,
                Regions = requested.Select(page => new PdfOcrPageRegion(page, 0, 0, 1, 1)).ToArray()
            };
            PdfOcrMergeResult recognized = await document.ReadWithOcrAsync(engine, settings, token).ConfigureAwait(false);
            logical = recognized.Document;
            foreach (PdfOcrPageMergeResult page in recognized.Pages) {
                // The fallback confidence stays at zero, below the acceptance threshold, so accepted words carry
                // provider-reported confidence. A missing-confidence warning is reported separately below.
                string confidence = page.Words.Count == 0 ? "unavailable" :
                    page.Words.Average(word => word.Confidence).ToString("0.000", System.Globalization.CultureInfo.InvariantCulture);
                diagnostics.Add(PageFinding("PDF_EPUB_PAGE_OCR_CONFIDENCE", OfficeDiagnosticSeverity.Information,
                    $"Mean confidence of {page.Words.Count} accepted OCR words: {confidence}.", page.PageNumber));
                foreach (string message in page.Diagnostics)
                    diagnostics.Add(PageFinding("PDF_EPUB_OCR_PROVIDER", OfficeDiagnosticSeverity.Warning, message, page.PageNumber));
                if (page.Words.Count > 0 && logical.GetPages(page.PageNumber).Any(HasBodyText)) {
                    diagnostics.Add(PageFinding("PDF_EPUB_PAGE_OCR", OfficeDiagnosticSeverity.Warning,
                        $"Reconstructed body text using {page.Words.Count} accepted OCR words. Review recognition before publication.",
                        page.PageNumber, OfficeConversionLossKind.Approximation));
                }
            }
        }
        int[] missing = logical.Pages.Where(page => !HasBodyText(page)).Select(page => page.PageNumber).ToArray();
        foreach (int page in missing) {
            diagnostics.Add(PageFinding("PDF_EPUB_PAGE_OCR_REQUIRED", OfficeDiagnosticSeverity.Warning,
                options.OcrEngine == null ? "No recoverable body text was found. This page may require OCR."
                    : !requested.Contains(page) ? "This page was outside the requested OCR selection."
                    : "OCR did not produce recoverable body text for this page.",
                page));
        }
        // Recognition is performed once per physical page. Preserve requested occurrence order for reflow.
        if (selected.Length != uniquePages.Length)
            logical = logical.WithPages(selected.Select(page => logical.GetPages(page)[0]).ToArray());
        return (logical, missing);
    }

    private static bool HasBodyText(PdfLogicalPage page) => page.TextBlocks.Any(block =>
        block.Kind != PdfLogicalElementKind.Footnote && !IsRunningText(page, block) && ContainsReadableText(block.Text));

    private static bool ContainsReadableText(string text) {
        for (int index = 0; index < text.Length; index++) {
            if (char.IsLetterOrDigit(text, index)) return true;
        }
        return false;
    }

    private static OfficeDiagnostic PageFinding(string code, OfficeDiagnosticSeverity severity, string message,
        int page, OfficeConversionLossKind loss = OfficeConversionLossKind.None) =>
        new OfficeDiagnostic(code, severity, message, $"page-{page}", "PDF", loss);
}
