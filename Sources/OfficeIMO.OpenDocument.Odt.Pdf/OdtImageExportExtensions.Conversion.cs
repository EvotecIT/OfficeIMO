using OfficeIMO.Core.Internal;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.OpenDocument;

using OfficeIMO.Word.OpenDocument;
using OfficeIMO.Word.Pdf;

namespace OfficeIMO.OpenDocument.Odt.Pdf;

public static partial class OdtImageExportExtensions {
    /// <summary>
    /// Renders the first page, or the one page <see cref="OfficeImageExportOptions.PageSelector"/> selects, using the
    /// encoding in the image options.
    /// </summary>
    public static OfficeImageExportResult ToImage(this OdtDocument document,
        OdtImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Image(options, "ODT", () => {
            ArgumentNullException.ThrowIfNull(document);
            WordImageExportOptions snapshot = ResolveImageOptions(options);
            OdtWordExportOptions conversion = ResolveConversion(options);
            return new OfficeImageExportOperation<WordImageExportOptions>(snapshot, snapshot.Format, snapshot.FileConflict,
                (format, effective) => Export(document, format, effective, conversion, CancellationToken.None),
                (format, effective, token) => Export(document, format, effective, conversion, token)).Export(cancellationToken);
        });

    /// <summary>Renders selected source surfaces using the encoding in the image options.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this OdtDocument document,
        OdtImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "ODT", () =>
            CreateImageOperation(document, ResolveImageOptions(options), ResolveConversion(options)).Export(cancellationToken));

    /// <summary>Renders selected source surfaces asynchronously under one shared operation deadline and budget.</summary>
    /// <remarks>The result carries the combined findings of every image; <c>OnReport</c> is not called.</remarks>
    public static async Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(this OdtDocument document,
        OdtImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var resolved = ResolveImageOptions(options);
        IReadOnlyList<OfficeImageExportResult> images = await CreateImageOperation(document, resolved, ResolveConversion(options))
            .ExportAsync(cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>(images,
            OfficeImageExportEvidence.CreateReport("ODT", resolved.Format,
                images.SelectMany(image => image.Diagnostics), images.Count, timer.Elapsed));
    }

    /// <summary>Saves selected source surfaces through the shared atomic file and fidelity policies.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this OdtDocument document, string folderPath,
        OdtImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var resolved = ResolveImageOptions(options);
        var saved = CreateImageOperation(document, resolved, ResolveConversion(options)).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("ODT", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Saves selected source surfaces asynchronously without retaining earlier encoded payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this OdtDocument document, string folderPath,
        OdtImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var resolved = ResolveImageOptions(options);
        var saved = await CreateImageOperation(document, resolved, ResolveConversion(options))
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("ODT", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<WordImageExportOptions> CreateImageOperation(
        OdtDocument document, WordImageExportOptions options, OdtWordExportOptions? conversionOptions) {
        ArgumentNullException.ThrowIfNull(document);
        OdtWordExportOptions? conversion = conversionOptions;
        return new OfficeImageExportBatchOperation<WordImageExportOptions>(options, options.Format, options.FileConflict,
            (format, effective) => {
                var results = new List<OfficeImageExportResult>();
                ExportEach(document, format, effective, conversion, results.Add, CancellationToken.None);
                return results.AsReadOnly();
            },
            exportEach: (format, effective, consumer, token) => ExportEach(document, format, effective, conversion, consumer, token));
    }

    private static WordImageExportOptions ResolveImageOptions(OdtImageExportOptions? options) {
        OdtImageExportOptions effective = options?.Clone() ?? new OdtImageExportOptions();
        effective.Validate();
        return effective.ToTargetOptions();
    }

    private static OdtWordExportOptions ResolveConversion(OdtImageExportOptions? options) => (options?.Clone() ?? new OdtImageExportOptions()).ToConversionOptions();
}
