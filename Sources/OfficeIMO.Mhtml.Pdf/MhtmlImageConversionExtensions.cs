using OfficeIMO.Core.Internal;
using System.Collections.Generic;
using System.Linq;
using System.Diagnostics;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Html.Pdf;

namespace OfficeIMO.Mhtml;

/// <summary>Renders MHTML through the existing PDF layout and shared image-export owners.</summary>
public static class MhtmlImageConversionExtensions {
    /// <summary>Renders selected pages, retaining MHTML conversion and PDF rendering diagnostics.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this MhtmlDocument document,
        MhtmlImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "MHTML", () =>
            CreateOperation(document, options).Export(cancellationToken));

    /// <summary>Asynchronously renders selected pages and returns the images with their combined fidelity report.</summary>
    public static async Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(this MhtmlDocument document,
        MhtmlImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        MhtmlImageExportOptions effective = options?.Clone() ?? new MhtmlImageExportOptions();
        IReadOnlyList<OfficeImageExportResult> images = await CreateOperation(document, effective)
            .ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>(images,
            OfficeImageExportEvidence.CreateReport("MHTML", effective.Format,
                images.SelectMany(image => image.Diagnostics), images.Count, timer.Elapsed));
    }

    /// <summary>Saves selected pages using shared atomic image files, limits, and loss rejection.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this MhtmlDocument document, string folderPath,
        MhtmlImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        MhtmlImageExportOptions effective = options?.Clone() ?? new MhtmlImageExportOptions();
        var saved = CreateOperation(document, effective).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("MHTML", effective.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Saves selected pages asynchronously while releasing completed image payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this MhtmlDocument document, string folderPath,
        MhtmlImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        MhtmlImageExportOptions effective = options?.Clone() ?? new MhtmlImageExportOptions();
        var saved = await CreateOperation(document, effective).SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("MHTML", effective.Format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<PdfImageExportOptions> CreateOperation(MhtmlDocument document,
        MhtmlImageExportOptions? options) {
        ArgumentNullException.ThrowIfNull(document);
        MhtmlImageExportOptions source = options?.Clone() ?? new MhtmlImageExportOptions();
        // The image options' LossPolicy is the one loss switch for the whole call; validation keeps the layout's at Report.
        source.Validate();
        PdfImageExportOptions image = source.ToPdfImageOptions();
        HtmlPdfExportOptions conversion = source.LayoutOptions.Clone();
        conversion.UsesBrowserBlockSpacing = false;
        conversion.RenderingProfile(new OfficeRenderingProfile("mhtml-image", image.Fonts,
            image.TextShapingProvider, image.TextShapingLanguage, image.ImageCodec), OfficeRenderingProfileApplyMode.Overlay);
        return new OfficeImageExportBatchOperation<PdfImageExportOptions>(image, image.Format, image.FileConflict,
            (_, effective) => Collect(document, effective, conversion),
            exportEach: (_, effective, consumer, token) => Render(document, effective, conversion, consumer, token));
    }

    private static IReadOnlyList<OfficeImageExportResult> Collect(MhtmlDocument document, PdfImageExportOptions image,
        HtmlPdfExportOptions conversion) {
        var results = new List<OfficeImageExportResult>();
        Render(document, image, conversion, results.Add, default);
        return results.AsReadOnly();
    }

    private static void Render(MhtmlDocument document, PdfImageExportOptions image, HtmlPdfExportOptions conversion,
        OfficeImageExportConsumer consumer, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentConversionResult converted = document.ConvertToPdfWithEvidence(conversion, cancellationToken);
        using (converted.Value) {
            PdfReadDocument pages = PdfConversionEvidence.RunPages(converted, "MHTML",
                () => converted.Value.GetReadSnapshot(cancellationToken: cancellationToken).Document);
            pages.CreateImageExportOperation(image).ExportEach(result => {
                var diagnostics = PdfImageExportEngine.MapConversionDiagnostics(converted).Concat(result.Diagnostics).ToArray();
                consumer(image.EnsureAccepted(result.WithDiagnostics(diagnostics)));
            }, cancellationToken);
        }
    }
}
