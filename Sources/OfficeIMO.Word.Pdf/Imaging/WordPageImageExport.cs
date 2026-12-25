using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Word.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word;

/// <summary>
/// Thin image-export adapter over the canonical Word page layout and PDF page scenes.
/// It owns selection and option mapping, never document measurement or pagination.
/// </summary>
internal static class WordPageImageExport {
    internal static int EstimatePageCount(WordDocument document, WordImageExportOptions options) =>
        OpenPages(document, options, CancellationToken.None).Document.Pages.Count;

    internal static int EstimatePageCount(WordDocument document, WordPdfExportOptions layout) =>
        OpenPages(document, layout, CancellationToken.None).Document.Pages.Count;

    /// <summary>Renders the one page the selector names, or the first page without a selector.</summary>
    internal static OfficeImageExportResult Render(WordDocument document,
        OfficeImageExportFormat format, WordImageExportOptions options, CancellationToken cancellationToken) {
        OfficeImageExportResult? single = null;
        RenderPages(document, format, options, singlePage: true, result => single = result, cancellationToken);
        return single ?? throw new InvalidOperationException("The selected Word page produced no image.");
    }

    internal static async Task<OfficeImageExportResult> RenderAsync(WordDocument document,
        OfficeImageExportFormat format, WordImageExportOptions options, CancellationToken cancellationToken) {
        OfficeImageExportResult? single = null;
        await RenderPagesAsync(document, format, options, singlePage: true, (result, _) => {
            single = result;
            return Task.CompletedTask;
        }, cancellationToken).ConfigureAwait(false);
        return single ?? throw new InvalidOperationException("The selected Word page produced no image.");
    }

    /// <summary>
    /// Lays the document out once, then renders the selected pages through the PDF page engine, which renders up to
    /// <see cref="OfficeImageExportOptions.MaxDegreeOfParallelism"/> pages at a time and hands them over in page order.
    /// </summary>
    internal static void RenderPages(WordDocument document, OfficeImageExportFormat format,
        WordImageExportOptions options, OfficeImageExportConsumer consumer, CancellationToken cancellationToken) =>
        RenderPages(document, format, options, singlePage: false, consumer, cancellationToken);

    internal static Task RenderPagesAsync(WordDocument document, OfficeImageExportFormat format,
        WordImageExportOptions options, OfficeImageExportAsyncConsumer consumer, CancellationToken cancellationToken) =>
        RenderPagesAsync(document, format, options, singlePage: false, consumer, cancellationToken);

    private static void RenderPages(WordDocument document, OfficeImageExportFormat format, WordImageExportOptions options,
        bool singlePage, OfficeImageExportConsumer consumer, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(consumer);
        var pages = OpenPages(document, options, cancellationToken);
        PdfCore.PdfImageExportEngine.ExportEach(pages.Document,
            options.ToPdfImageOptions(format, ResolveSelector(options, pages.Document.Pages.Count, singlePage)),
            result => consumer(result.WithIdentity(result.Name, "Word document")),
            PdfCore.PdfImageExportEngine.MapConversionDiagnostics(pages.Conversion),
            cancellationToken);
    }

    private static async Task RenderPagesAsync(WordDocument document, OfficeImageExportFormat format, WordImageExportOptions options,
        bool singlePage, OfficeImageExportAsyncConsumer consumer, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(consumer);
        var pages = OpenPages(document, options, cancellationToken);
        await PdfCore.PdfImageExportEngine.ExportEachAsync(pages.Document,
            options.ToPdfImageOptions(format, ResolveSelector(options, pages.Document.Pages.Count, singlePage)),
            (result, token) => consumer(result.WithIdentity(result.Name, "Word document"), token),
            PdfCore.PdfImageExportEngine.MapConversionDiagnostics(pages.Conversion),
            cancellationToken).ConfigureAwait(false);
    }

    internal static WordDocumentVisualInfo CreateSnapshot(WordDocument document, WordImageExportOptions options) =>
        CreateSnapshots(document, options, singlePage: true, CancellationToken.None)[0];

    internal static IReadOnlyList<WordDocumentVisualInfo> CreateSnapshots(WordDocument document,
        WordImageExportOptions options, CancellationToken cancellationToken = default) =>
        CreateSnapshots(document, options, singlePage: false, cancellationToken);

    private static IReadOnlyList<WordDocumentVisualInfo> CreateSnapshots(WordDocument document,
        WordImageExportOptions options, bool singlePage, CancellationToken cancellationToken) {
        using OfficeImageExportExecutionScope execution = OfficeImageExportExecutionScope.Start(options.RenderTimeout, cancellationToken);
        try {
            var pages = OpenPages(document, options, execution.Token);
            int pageCount = pages.Document.Pages.Count;
            IReadOnlyList<int> selection = ResolveSelector(options, pageCount, singlePage)?.ResolveOutputs(pageCount, options.MaxOutputs)
                ?? Enumerable.Range(1, pageCount).ToArray();
            if (selection.Count > options.MaxOutputs)
                throw new OfficeLimitExceededException(OfficeLimitOwners.ImageExportBatch, "MaxOutputs", options.MaxOutputs, message: "Word page snapshot count exceeds " + nameof(options.MaxOutputs) + ".");
            var snapshots = new List<WordDocumentVisualInfo>(selection.Count);
            foreach (int pageNumber in selection) {
                execution.ThrowIfCancellationRequested();
                PdfCore.PdfReadPage page = pages.Document.Pages[pageNumber - 1];
                OfficeDrawing drawing = page.ToDrawing(execution.Token, scene => scene.ApplyImageExportOptions(options),
                    options.GetEffectiveScale(page.GetPageSizeInPoints().Width, page.GetPageSizeInPoints().Height), options.MaxRasterPixels);
                var diagnostics = new List<OfficeDiagnostic>(PdfCore.PdfImageExportEngine.MapConversionDiagnostics(pages.Conversion));
                foreach (PdfCore.PdfRenderCapabilityDiagnostic diagnostic in page.GetRenderCapabilityDiagnostics(cancellationToken: execution.Token))
                    diagnostics.Add(OfficeImageExportDiagnostics.Create(
                        diagnostic.SupportLevel == PdfCore.PdfRenderSupportLevel.Supported ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning,
                        diagnostic.Code, diagnostic.Message, "Word page " + pageNumber, diagnostic.LossKind));
                drawing.AppendFontDiagnostics(diagnostics, "Word page " + pageNumber);
                snapshots.Add(new WordDocumentVisualInfo(drawing, pageNumber - 1, diagnostics.AsReadOnly(), page.GetTextSpans(includeArtifactText: true, execution.Token)));
            }
            execution.ThrowIfCancellationRequested();
            return snapshots.AsReadOnly();
        } catch (OperationCanceledException exception) when (execution.IsTimeoutCancellation(exception)) {
            throw execution.CreateTimeoutException(exception);
        }
    }

    // Image options own loss handling, chart rendering and fonts; the layout options own pagination only.
    private static (PdfCore.PdfReadDocument Document, PdfCore.PdfDocumentConversionResult Conversion) OpenPages(
        WordDocument document, WordImageExportOptions options, CancellationToken cancellationToken) {
        WordPdfExportOptions layout = options.LayoutOptions.Clone();
        layout.ChartRendering = options.ChartRendering.Clone();
        if (options.Fonts.Faces.Count > 0 || options.TextShapingProvider != null || options.TextShapingLanguage != null || options.ImageCodec != null)
            layout.RenderingProfile(new OfficeRenderingProfile("Word image export", options.Fonts,
                options.TextShapingProvider, options.TextShapingLanguage, options.ImageCodec), OfficeRenderingProfileApplyMode.Overlay);
        return OpenPages(document, layout, cancellationToken);
    }

    private static (PdfCore.PdfReadDocument Document, PdfCore.PdfDocumentConversionResult Conversion) OpenPages(
        WordDocument document, WordPdfExportOptions layout, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfCore.PdfDocumentConversionResult conversion = document.ConvertToPdfWithEvidence(layout, cancellationToken);
        PdfCore.PdfReadDocument pages = PdfCore.PdfReadDocument.Open(
            PdfCore.PdfConversionEvidence.RunOutput(conversion, "Word", () => conversion.ToBytes(cancellationToken)),
            options: null, cancellationToken: cancellationToken);
        return (pages, conversion);
    }

    // A single image needs exactly one page: the first page without a selector, or the one page the selector names.
    private static OfficePageSelector? ResolveSelector(WordImageExportOptions options, int pageCount, bool singlePage) {
        if (!singlePage) return options.PageSelector;
        if (pageCount == 0) throw new InvalidOperationException("The document has no pages to export.");
        if (options.PageSelector == null) return OfficePageSelector.Parse("1");
        IReadOnlyList<int> pages = options.PageSelector.Resolve(pageCount);
        if (pages.Count != 1) {
            throw new ArgumentException("PageSelector selects " + pages.Count.ToString(CultureInfo.InvariantCulture) +
                " pages, but a single image needs exactly one. Use ToImages or SaveAsImages for several pages.",
                nameof(OfficeImageExportOptions.PageSelector));
        }
        return options.PageSelector;
    }
}
