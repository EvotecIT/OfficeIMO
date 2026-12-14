using OfficeIMO.Core.Internal;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOpenDocumentImageExportExtensions {
    /// <summary>Renders selected source surfaces using the encoding in the image options.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this OdpPresentation document,
        PowerPointImageExportOptions? imageOptions = null, PowerPointOpenDocumentConversionOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(imageOptions, "ODP", () =>
            CreateImageOperation(document, imageOptions?.Clone() ?? new PowerPointImageExportOptions(), conversionOptions).Export(cancellationToken));

    /// <summary>Renders selected source surfaces asynchronously under one shared operation deadline and budget.</summary>
    public static Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(this OdpPresentation document,
        PowerPointImageExportOptions? imageOptions = null, PowerPointOpenDocumentConversionOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(imageOptions, "ODP", () => {
            var resolved = imageOptions?.Clone() ?? new PowerPointImageExportOptions();
            return CreateImageOperation(document, resolved, conversionOptions).ExportAsync(cancellationToken);
        });

    /// <summary>Saves selected source surfaces through the shared atomic file and fidelity policies.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this OdpPresentation document, string folderPath,
        PowerPointImageExportOptions? imageOptions = null, PowerPointOpenDocumentConversionOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var resolved = imageOptions?.Clone() ?? new PowerPointImageExportOptions();
        var saved = CreateImageOperation(document, resolved, conversionOptions).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("ODP", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Saves selected source surfaces asynchronously without retaining earlier encoded payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this OdpPresentation document, string folderPath,
        PowerPointImageExportOptions? imageOptions = null, PowerPointOpenDocumentConversionOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var resolved = imageOptions?.Clone() ?? new PowerPointImageExportOptions();
        var saved = await CreateImageOperation(document, resolved, conversionOptions)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("ODP", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<PowerPointImageExportOptions> CreateImageOperation(
        OdpPresentation document, PowerPointImageExportOptions options, PowerPointOpenDocumentConversionOptions? conversionOptions) {
        ArgumentNullException.ThrowIfNull(document);
        PowerPointOpenDocumentConversionOptions? conversion = conversionOptions?.Clone();
        return new OfficeImageExportBatchOperation<PowerPointImageExportOptions>(options, options.Format, options.FileConflict,
            (format, effective) => {
                var results = new List<OfficeImageExportResult>();
                ExportEach(document, format, effective, conversion, results.Add, CancellationToken.None);
                return results.AsReadOnly();
            },
            exportEach: (format, effective, consumer, token) => ExportEach(document, format, effective, conversion, consumer, token));
    }
}
