using OfficeIMO.Core.Internal;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class OdpImageExportExtensions {
    /// <summary>Renders selected source surfaces using the encoding in the image options.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this OdpDocument document,
        OdpImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "ODP", () =>
            CreateImageOperation(document, ResolveImageOptions(options), ResolveConversion(options)).Export(cancellationToken));

    /// <summary>Renders selected source surfaces asynchronously under one shared operation deadline and budget.</summary>
    /// <remarks>The result carries the combined findings of every image; <c>OnReport</c> is not called.</remarks>
    public static async Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(this OdpDocument document,
        OdpImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var resolved = ResolveImageOptions(options);
        IReadOnlyList<OfficeImageExportResult> images = await CreateImageOperation(document, resolved, ResolveConversion(options))
            .ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>(images,
            OfficeImageExportEvidence.CreateReport("ODP", resolved.Format,
                images.SelectMany(image => image.Diagnostics), images.Count, timer.Elapsed));
    }

    /// <summary>Saves selected source surfaces through the shared atomic file and fidelity policies.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this OdpDocument document, string folderPath,
        OdpImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var resolved = ResolveImageOptions(options);
        var saved = CreateImageOperation(document, resolved, ResolveConversion(options)).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("ODP", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Saves selected source surfaces asynchronously without retaining earlier encoded payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this OdpDocument document, string folderPath,
        OdpImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var resolved = ResolveImageOptions(options);
        var saved = await CreateImageOperation(document, resolved, ResolveConversion(options))
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("ODP", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<PowerPointImageExportOptions> CreateImageOperation(
        OdpDocument document, PowerPointImageExportOptions options, OdpPowerPointExportOptions? conversionOptions) {
        ArgumentNullException.ThrowIfNull(document);
        OdpPowerPointExportOptions? conversion = conversionOptions;
        return new OfficeImageExportBatchOperation<PowerPointImageExportOptions>(options, options.Format, options.FileConflict,
            (format, effective) => {
                var results = new List<OfficeImageExportResult>();
                ExportEach(document, format, effective, conversion, results.Add, CancellationToken.None);
                return results.AsReadOnly();
            },
            exportEach: (format, effective, consumer, token) => ExportEach(document, format, effective, conversion, consumer, token));
    }

    private static PowerPointImageExportOptions ResolveImageOptions(OdpImageExportOptions? options) {
        OdpImageExportOptions effective = options?.Clone() ?? new OdpImageExportOptions();
        effective.Validate();
        return effective.ToTargetOptions();
    }

    private static OdpPowerPointExportOptions ResolveConversion(OdpImageExportOptions? options) => (options?.Clone() ?? new OdpImageExportOptions()).ToConversionOptions();
}
