using OfficeIMO.Epub;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

internal static partial class PdfEpubConversion {
    internal static async Task<OfficeConversionReport> ConvertAsync(Stream input, Stream output,
        OfficeConversionOptions conversion, PdfEpubOptions options, CancellationToken token) {
        ValidateOptions(options);
        PdfLoadOptions load = (conversion.PdfLoad ?? new()).Clone(conversion.MaximumInputBytes,
            conversion.PdfLoad?.Password ?? conversion.SourcePassword);
        PdfPageSelection? selection = load.PageSelection;
        if (selection != null) CheckSelectionBudget(selection, options.MaximumPages, token);
        using PdfDocument document = await PdfDocument.LoadAsync(input, load, token).ConfigureAwait(false);
        var source = document.GetReadSnapshot(load, token).Document;
        source.DemandContentExtraction("EPUB publication");
        int pageCount = source.Pages.Count;
        if (options.OcrPages?.Ranges.Any(range => range.LastPage > pageCount) == true)
            throw new ArgumentOutOfRangeException(nameof(options.OcrPages), "OCR page selection exceeds the source page count.");
        if (selection == null && pageCount > options.MaximumPages)
            throw PdfReadLimitException.Create(PdfReadLimitKind.Pages, options.MaximumPages, pageCount);
        int[] selected = selection?.ToPageNumbers(pageCount, nameof(load.PageSelection))
            ?? Enumerable.Range(1, pageCount).ToArray();
        if (selected.Length == 0) throw new InvalidDataException("PDF-to-EPUB requires at least one selected page.");

        string sourceName = conversion.SourceName!;
        string targetName = conversion.TargetName!;
        options.Title = Prefer(options.Title, source.Metadata.Title, Path.GetFileNameWithoutExtension(sourceName)) ?? "Book";
        options.Author = Prefer(options.Author, source.Metadata.Author);
        var diagnostics = new List<OfficeDiagnostic>();
        string? inheritedLanguage = Prefer(source.CatalogLanguage);
        if (string.IsNullOrWhiteSpace(options.Language) && inheritedLanguage != null && !EpubLanguageTag.IsWellFormed(inheritedLanguage)) {
            diagnostics.Add(new OfficeDiagnostic("PDF_EPUB_SOURCE_LANGUAGE", OfficeDiagnosticSeverity.Warning,
                "The PDF language tag could not be used. The EPUB language is undetermined.",
                format: "PDF", lossKind: OfficeConversionLossKind.Approximation));
            inheritedLanguage = null;
        }
        options.Language = Prefer(options.Language, inheritedLanguage) ?? "und";

        EpubPublication publication;
        if (options.Layout == PdfEpubLayout.FixedLayout) {
            publication = BuildFixedLayout(document, options, selected, conversion.MaximumOutputBytes, diagnostics, token);
        } else {
            var semantic = await ReadReflowPagesAsync(document, load, selected, options, sourceName, diagnostics, token)
                .ConfigureAwait(false);
            if (semantic.MissingTextPages.Length > 0) {
                if (options.Layout == PdfEpubLayout.Reflowable) {
                    const string message = "Reflowable EPUB requires body text on every selected PDF page. Supply OCR or select fixed layout.";
                    diagnostics.Add(new OfficeDiagnostic("PDF_EPUB_REFLOW_UNAVAILABLE", OfficeDiagnosticSeverity.Error, message,
                        format: "PDF", lossKind: OfficeConversionLossKind.Failure));
                    throw new OfficeConversionException(message, new OfficeConversionReport(sourceName, targetName, diagnostics: diagnostics));
                }
            }

            var unresolved = new HashSet<int>(semantic.MissingTextPages);
            if (selected.All(unresolved.Contains)) {
                diagnostics.Add(new OfficeDiagnostic("PDF_EPUB_AUTO_FIXED_LAYOUT", OfficeDiagnosticSeverity.Information,
                    "Auto selected fixed layout because no selected page has recoverable body text.", format: "PDF"));
                publication = BuildFixedLayout(document, options, selected, conversion.MaximumOutputBytes, diagnostics, token);
            } else {
                if (unresolved.Count != 0)
                    diagnostics.Add(new OfficeDiagnostic("PDF_EPUB_AUTO_HYBRID", OfficeDiagnosticSeverity.Information,
                        "Auto preserved unresolved pages as fixed-layout images within the reflowable book.", format: "PDF"));
                publication = await BuildReflowableAsync(document, semantic.Document, options, unresolved,
                    conversion.MaximumOutputBytes, diagnostics, token).ConfigureAwait(false);
            }
        }

        if (conversion.FailOnLoss)
            new OfficeConversionReport(sourceName, targetName, diagnostics: diagnostics).ThrowIfLoss();
        EpubWriteReport write = publication.WriteStaged(output,
            new EpubSaveOptions { MaxOutputBytes = conversion.MaximumOutputBytes }, token);
        return new OfficeConversionReport(sourceName, targetName, itemsWritten: 1, diagnostics: diagnostics.Concat(write.Diagnostics));
    }

    private static void CheckSelectionBudget(PdfPageSelection selection, int maximumPages, CancellationToken token) {
        long count = 0;
        foreach (PdfPageRange range in selection.Ranges) {
            token.ThrowIfCancellationRequested();
            count += range.PageCount;
            if (count > maximumPages)
                throw PdfReadLimitException.Create(PdfReadLimitKind.Pages, maximumPages, count);
        }
    }

    private static void ValidateOptions(PdfEpubOptions options) {
        if (options.Layout is not (PdfEpubLayout.Auto or PdfEpubLayout.Reflowable or PdfEpubLayout.FixedLayout))
            throw new ArgumentOutOfRangeException(nameof(options.Layout));
        if (options.MaximumPages < 1)
            throw new ArgumentOutOfRangeException(nameof(options.MaximumPages));
        if (double.IsNaN(options.RenderDpi) || double.IsInfinity(options.RenderDpi) || options.RenderDpi <= 0)
            throw new ArgumentOutOfRangeException(nameof(options.RenderDpi));
        if (double.IsNaN(options.OcrDpi) || double.IsInfinity(options.OcrDpi) || options.OcrDpi <= 0)
            throw new ArgumentOutOfRangeException(nameof(options.OcrDpi));
        if (options.OcrEngine == null && (!string.IsNullOrWhiteSpace(options.OcrLanguage) || options.OcrPages != null))
            throw new ArgumentException("OCR language and page selection require a configured OCR engine.", nameof(options));
        if (options.Layout == PdfEpubLayout.FixedLayout && options.OcrEngine != null)
            throw new ArgumentException("OCR is used only when reconstructing reflowable content.", nameof(options));
    }

    private static string? Prefer(params string?[] values) =>
        values.FirstOrDefault(value => !string.IsNullOrWhiteSpace(value))?.Trim();
}
