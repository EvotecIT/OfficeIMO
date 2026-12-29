using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.DjVu;

namespace OfficeIMO.DjVu.Pdf;

internal static class DjVuPdfConversionEngine {
    // Entry points pass the validated snapshot from DjVuPdfExportOptions.CreateEffective.
    internal static PdfDocumentConversionResult Convert(DjVuDocument document, DjVuPdfExportOptions settings, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(document);
        token.ThrowIfCancellationRequested();
        if (settings.OcrEngine != null) throw new InvalidOperationException("An explicit OCR engine requires ToPdfAsync, SaveAsPdfAsync or another asynchronous conversion entrypoint.");
        PdfCreateOptions pdfOptions = settings.CreatePdfSnapshot();
        return Build(document, settings, pdfOptions, Select(document, settings, pdfOptions, token), null, token);
    }

    internal static async Task<PdfDocumentConversionResult> ConvertAsync(DjVuDocument document, DjVuPdfExportOptions settings, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(document);
        token.ThrowIfCancellationRequested();
        PdfCreateOptions pdfOptions = settings.CreatePdfSnapshot();
        var pages = Select(document, settings, pdfOptions, token);
        OfficeDocumentOcrExecutionResult? ocr = null;
        if (settings.OcrEngine != null) {
            int[] missing = pages.Where(p => p.GetText(token).Status == DjVuTextStatus.Absent || p.GetText(token).Status == DjVuTextStatus.Empty)
                .Select(p => p.Number).ToArray();
            if (missing.Length > 0) ocr = await RecognizeAsync(document, settings, missing, pages.Length, token).ConfigureAwait(false);
        }
        return Build(document, settings, pdfOptions, pages, ocr, token);
    }

    private static async Task<OfficeDocumentOcrExecutionResult> RecognizeAsync(DjVuDocument document, DjVuPdfExportOptions settings, int[] missing,
        int pageCount, CancellationToken token) {
        var readerOptions = ReaderOptions.CreateSafeIngestion();
        readerOptions.ResourceLimits!.MaxAssets = pageCount;
        readerOptions.ResourceLimits.MaxAssetBytes = settings.MaxTotalImageBytes;
        var input = document.ReadDocument(formatOptions: new ReaderDjVuOptions {
            PageSelector = OfficePageSelector.From(missing), ImageMode = ReaderDjVuImageMode.MissingTextPages, RenderOptions = settings.RenderOptions,
            LoadOptions = document.ReadOptions, MaxPageImages = pageCount, MaxPageImageBytes = settings.MaxImageBytesPerPage,
            MaxTotalPageImageBytes = settings.MaxTotalImageBytes
        }, options: readerOptions, cancellationToken: token);
        return await input.ApplyOcrAsync(settings.OcrEngine!, settings.OcrOptions, token).ConfigureAwait(false);
    }

    // Each selected page becomes one PDF page, so the generated page limit bounds the selection before any page is rendered.
    private static DjVuPage[] Select(DjVuDocument document, DjVuPdfExportOptions settings, PdfCreateOptions pdfOptions, CancellationToken token) {
        DjVuPage[] pages = DjVuPageSelection.Select(document, settings.PageSelector?.Resolve(document.Pages.Count), pdfOptions.MaxGeneratedPages ?? int.MaxValue,
            nameof(pdfOptions.MaxGeneratedPages), token);
        settings.SelectedPageCount = pages.Length;
        return pages;
    }

    private static PdfDocumentConversionResult Build(DjVuDocument document, DjVuPdfExportOptions settings, PdfCreateOptions pdfOptions,
        DjVuPage[] pages, OfficeDocumentOcrExecutionResult? ocr, CancellationToken token) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.DjVu, () => BuildCore(document, settings, pdfOptions, pages, ocr, token));

    private static PdfDocumentConversionResult BuildCore(DjVuDocument document, DjVuPdfExportOptions settings, PdfCreateOptions pdfOptions, DjVuPage[] pages, OfficeDocumentOcrExecutionResult? ocr, CancellationToken token) {
        var pdfReport = new PdfConversionReport();
        pdfOptions.UseContentStreamCompressionByDefault();
        pdfOptions.ReportDiagnosticsTo(pdfReport, "OfficeIMO.DjVu.Pdf");
        var pdf = PdfDocument.CreateForImportedLayout(pdfOptions);
        var pageReports = new List<DjVuPdfPageReport>();
        var diagnostics = new List<OfficeDiagnostic>();
        var textBudget = new DjVuPdfTextBudget(settings);
        var navigation = DjVuPdfNavigation.Project(document, pages, diagnostics, token);
        var assets = (ocr?.Document.Assets ?? Array.Empty<OfficeDocumentAsset>()).Where(a => a.Location.PageNumber.HasValue)
            .ToDictionary(a => a.Location.PageNumber!.Value);
        var recognitions = (ocr?.Recognitions ?? Array.Empty<OfficeDocumentOcrRecognition>()).ToDictionary(r => r.CandidateId, StringComparer.Ordinal);
        long imageBytes = 0;
        foreach (var page in pages) {
            token.ThrowIfCancellationRequested();
            double width = page.DisplayWidth * 72.0 / page.Dpi, height = page.DisplayHeight * 72.0 / page.Dpi;
            byte[] payload;
            int imageWidth, imageHeight;
            if (assets.TryGetValue(page.Number, out var asset)) {
                payload = asset.PayloadBytes!; imageWidth = asset.Width!.Value; imageHeight = asset.Height!.Value;
                foreach (var diagnostic in ocr!.Document.Diagnostics.Where(d => d.Code.StartsWith("djvu.render.", StringComparison.Ordinal) && d.Location?.PageNumber == page.Number))
                    Add(diagnostics, diagnostic.Code, diagnostic.Message, diagnostic.Code == "djvu.render.annotation-omitted"
                        ? OfficeConversionLossKind.Omission : OfficeConversionLossKind.Approximation, page.Number);
            } else {
                long remaining = settings.MaxTotalImageBytes - imageBytes;
                if (remaining <= 0) throw DjVuLimit.Exceeded(nameof(DjVuPdfExportOptions.MaxTotalImageBytes), settings.MaxTotalImageBytes);
                var rendered = page.Render(settings.RenderOptions, token);
                payload = OfficeRasterImageEncoder.Encode(rendered.Image, OfficeImageExportFormat.Png, null,
                    Math.Min(settings.MaxImageBytesPerPage, remaining), token);
                imageWidth = rendered.Image.Width; imageHeight = rendered.Image.Height;
                diagnostics.AddRange(rendered.Diagnostics);
            }
            if (payload.LongLength > settings.MaxTotalImageBytes - imageBytes)
                throw DjVuLimit.Exceeded(nameof(DjVuPdfExportOptions.MaxTotalImageBytes), settings.MaxTotalImageBytes, (long)imageBytes + payload.LongLength);
            imageBytes += payload.LongLength;
            if (settings.RenderOptions.Dpi.HasValue && settings.RenderOptions.Dpi.Value < page.Dpi)
                Add(diagnostics, "djvu.pdf.image-downsampled", "The page image uses a lower resolution than the source.", OfficeConversionLossKind.Approximation, page.Number);
            var stored = page.GetText(token);
            if (stored.Status == DjVuTextStatus.Corrupt)
                Add(diagnostics, "djvu.pdf.stored-text-corrupt", stored.Diagnostic ?? "The stored text is corrupt and was not replaced with OCR.", OfficeConversionLossKind.Omission, page.Number);
            long before = textBudget.Characters;
            var textSource = DjVuPdfTextSource.None;
            OfficeDocumentRecognitionEvidence? evidence = null;
            pdf.Compose(builder => builder.Page(p => p.Size(global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height)).Margin(global::OfficeIMO.OfficeLength.Points(0)).Canvas(canvas => {
                canvas.Image(payload, global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height));
                foreach (var entry in navigation.Where(e => e.SourcePage == page.Number))
                    canvas.OutlineNavigation(entry.Title, entry.Level, 0, 0, entry.Uri, entry.Order);
                if (!settings.IncludeText) {
                    if (stored.Status == DjVuTextStatus.Present) Add(diagnostics, "djvu.pdf.stored-text-omitted", "Stored text was excluded by the conversion options.", OfficeConversionLossKind.Omission, page.Number);
                    return;
                }
                if (stored.Status == DjVuTextStatus.Present) {
                    DjVuPdfText.AddStored(canvas, page, stored, textBudget, diagnostics, token);
                    textSource = DjVuPdfTextSource.StoredText;
                } else if (recognitions.TryGetValue("djvu-page-" + page.Number + "-ocr", out var recognized)) {
                    if (DjVuPdfText.AddOcr(canvas, page, recognized.Result, imageWidth, imageHeight, textBudget, diagnostics, token)) {
                        textSource = DjVuPdfTextSource.Ocr;
                        evidence = ocr!.Document.Blocks.FirstOrDefault(b => b.Location.PageNumber == page.Number && b.Recognition != null)?.Recognition;
                        Add(diagnostics, "djvu.pdf.ocr-text", "Searchable text was recognized by the explicitly supplied OCR engine.", OfficeConversionLossKind.Approximation, page.Number);
                    }
                }
            })));
            pageReports.Add(new DjVuPdfPageReport(page.Number, pageReports.Count + 1, stored.Status, textSource,
                imageWidth, imageHeight, width, height, textBudget.Characters - before, evidence));
        }
        if (ocr != null) foreach (var diagnostic in ocr.Diagnostics) Add(diagnostics, diagnostic.Code, diagnostic.Message,
            diagnostic.Severity == OfficeDiagnosticSeverity.Information ? OfficeConversionLossKind.None : OfficeConversionLossKind.Approximation,
            diagnostic.Location?.PageNumber);
        token.ThrowIfCancellationRequested();
        return new PdfDocumentConversionResult(pdf, pdfReport).WithSourceConversionReport(
            new DjVuPdfConversionReport(document.SourceSha256, pageReports, diagnostics, ocr?.Report));
    }

    internal static void Add(List<OfficeDiagnostic> diagnostics, string code, string message, OfficeConversionLossKind kind, int? page) =>
        diagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(code, kind == global::OfficeIMO.OfficeConversionLossKind.None ? global::OfficeIMO.OfficeDiagnosticSeverity.Information : global::OfficeIMO.OfficeDiagnosticSeverity.Warning, message, page.HasValue ? "page " + page.Value : null, "OfficeIMO.DjVu.Pdf", kind));
}
