using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;

using OfficeIMO.Html;

namespace OfficeIMO.Html.Pdf;

public static partial class HtmlImageExportExtensions {
    /// <summary>Renders a batch using the encoding and selection in the options.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this HtmlConversionDocument document, HtmlRenderOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "HTML", () => {
            HtmlRenderOptions resolved = options?.Clone() ?? new HtmlRenderOptions();
            return CreateHtmlConversionDocumentImageBatchOperation(document, resolved).Export(cancellationToken);
        });

    /// <summary>Renders a batch asynchronously using the same options and evidence contract.</summary>
    public static Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(this HtmlConversionDocument document, HtmlRenderOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "HTML", () => {
            HtmlRenderOptions resolved = options?.Clone() ?? new HtmlRenderOptions();
            return CreateHtmlConversionDocumentImageBatchOperation(document, resolved).ExportAsync(cancellationToken);
        });

    /// <summary>Saves selected images without retaining payloads and returns aggregate conversion evidence.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this HtmlConversionDocument document, string folderPath,
        HtmlRenderOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        HtmlRenderOptions resolved = options?.Clone() ?? new HtmlRenderOptions();
        OfficeImageExportBatchSaveResult saved = CreateHtmlConversionDocumentImageBatchOperation(document, resolved).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("HTML", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves selected images, retaining paths and evidence rather than encoded payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this HtmlConversionDocument document, string folderPath,
        HtmlRenderOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        HtmlRenderOptions resolved = options?.Clone() ?? new HtmlRenderOptions();
        OfficeImageExportBatchSaveResult saved = await CreateHtmlConversionDocumentImageBatchOperation(document, resolved)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("HTML", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<HtmlRenderOptions> CreateHtmlConversionDocumentImageBatchOperation(
        HtmlConversionDocument document, HtmlRenderOptions options) {
        ArgumentNullException.ThrowIfNull(document);
        return new OfficeImageExportBatchOperation<HtmlRenderOptions>(options, options.Format, options.FileConflict,
            (encoding, effective) => {
                var images = new List<OfficeImageExportResult>();
                document.RenderImages(encoding, images.Add, effective);
                return images.AsReadOnly();
            },
            exportEach: (encoding, effective, consumer, token) => document.RenderImages(encoding, consumer, effective, token),
            exportEachAsync: (encoding, effective, consumer, token) => document.RenderImagesAsync(encoding, consumer, effective, token));
    }
}
