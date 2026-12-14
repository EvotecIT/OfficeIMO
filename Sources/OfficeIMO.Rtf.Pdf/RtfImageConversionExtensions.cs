using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Rtf.Pdf;

/// <summary>Renders RTF through the existing PDF layout and shared image-export owners.</summary>
public static class RtfImageConversionExtensions {
    /// <summary>Renders selected pages, retaining RTF conversion and PDF rendering diagnostics.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this RtfDocument document,
        PdfImageExportOptions? imageOptions = null, RtfPdfExportOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(imageOptions, "RTF", () =>
            CreateOperation(document, imageOptions, conversionOptions).Export(cancellationToken));

    /// <summary>Streams selected pages without retaining earlier encoded payloads.</summary>
    public static void ToImages(this RtfDocument document, OfficeImageExportConsumer consumer,
        PdfImageExportOptions? imageOptions = null, RtfPdfExportOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(imageOptions, "RTF", consumer, each =>
            CreateOperation(document, imageOptions, conversionOptions).ExportEach(each, cancellationToken));

    /// <summary>Renders selected pages asynchronously under the shared deadline and cancellation policy.</summary>
    public static Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(this RtfDocument document,
        PdfImageExportOptions? imageOptions = null, RtfPdfExportOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(imageOptions, "RTF", () =>
            CreateOperation(document, imageOptions, conversionOptions).ExportAsync(cancellationToken));

    /// <summary>Saves selected pages using shared atomic image files, limits, and loss rejection.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this RtfDocument document, string folderPath,
        PdfImageExportOptions? imageOptions = null, RtfPdfExportOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        PdfImageExportOptions options = imageOptions?.Clone() ?? new PdfImageExportOptions();
        var saved = CreateOperation(document, options, conversionOptions).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("RTF", options.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Saves selected pages asynchronously while releasing completed image payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this RtfDocument document, string folderPath,
        PdfImageExportOptions? imageOptions = null, RtfPdfExportOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        PdfImageExportOptions options = imageOptions?.Clone() ?? new PdfImageExportOptions();
        var saved = await CreateOperation(document, options, conversionOptions).SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("RTF", options.Format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<PdfImageExportOptions> CreateOperation(RtfDocument document,
        PdfImageExportOptions? imageOptions, RtfPdfExportOptions? conversionOptions) {
        ArgumentNullException.ThrowIfNull(document);
        PdfImageExportOptions image = imageOptions?.Clone() ?? new PdfImageExportOptions();
        // The image options' LossPolicy is the one loss switch for the whole call; the conversion options' own is not read.
        RtfPdfExportOptions requested = conversionOptions?.Clone() ?? new RtfPdfExportOptions();
        requested.LossPolicy = OfficeLossPolicy.Report;
        requested.PdfOptions.RenderingProfile(new OfficeRenderingProfile("rtf-image", image.Fonts,
            image.TextShapingProvider, image.TextShapingLanguage, image.ImageCodec, image.Policy), OfficeRenderingProfileApplyMode.Overlay);
        RtfPdfExportOptions conversion = RtfPdfExportOptions.CreateEffective(requested);
        return new OfficeImageExportBatchOperation<PdfImageExportOptions>(image, image.Format, image.FileConflict,
            (_, effective) => Collect(document, effective, conversion),
            exportEach: (_, effective, consumer, token) => Render(document, effective, conversion, consumer, token));
    }

    private static IReadOnlyList<OfficeImageExportResult> Collect(RtfDocument document, PdfImageExportOptions image,
        RtfPdfExportOptions conversion) {
        var results = new List<OfficeImageExportResult>();
        Render(document, image, conversion, results.Add, default);
        return results.AsReadOnly();
    }

    private static void Render(RtfDocument document, PdfImageExportOptions image, RtfPdfExportOptions conversion,
        OfficeImageExportConsumer consumer, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentConversionResult converted = document.ConvertEffective(conversion.Clone(), cancellationToken);
        using (converted.Value) {
            converted.Value.CreateImageExportOperation(image).ExportEach(result => {
                var diagnostics = PdfImageExportEngine.MapConversionDiagnostics(converted).Concat(result.Diagnostics).ToArray();
                consumer(image.EnsureAccepted(result.WithDiagnostics(diagnostics)));
            }, cancellationToken);
        }
    }
}
