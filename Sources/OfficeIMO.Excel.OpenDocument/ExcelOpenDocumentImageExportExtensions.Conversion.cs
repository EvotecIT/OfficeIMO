using OfficeIMO.Core.Internal;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOpenDocumentImageExportExtensions {
    /// <summary>Renders selected source surfaces using the encoding in the image options.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this OdsDocument document,
        ExcelImageExportOptions? imageOptions = null, ExcelOpenDocumentConversionOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(imageOptions, "ODS", () =>
            CreateImageOperation(document, imageOptions?.Clone() ?? new ExcelImageExportOptions(), conversionOptions).Export(cancellationToken));

    /// <summary>Renders selected source surfaces asynchronously under one shared operation deadline and budget.</summary>
    public static Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(this OdsDocument document,
        ExcelImageExportOptions? imageOptions = null, ExcelOpenDocumentConversionOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(imageOptions, "ODS", () => {
            var resolved = imageOptions?.Clone() ?? new ExcelImageExportOptions();
            return CreateImageOperation(document, resolved, conversionOptions).ExportAsync(cancellationToken);
        });

    /// <summary>Saves selected source surfaces through the shared atomic file and fidelity policies.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this OdsDocument document, string folderPath,
        ExcelImageExportOptions? imageOptions = null, ExcelOpenDocumentConversionOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var resolved = imageOptions?.Clone() ?? new ExcelImageExportOptions();
        var saved = CreateImageOperation(document, resolved, conversionOptions).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("ODS", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Saves selected source surfaces asynchronously without retaining earlier encoded payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this OdsDocument document, string folderPath,
        ExcelImageExportOptions? imageOptions = null, ExcelOpenDocumentConversionOptions? conversionOptions = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var resolved = imageOptions?.Clone() ?? new ExcelImageExportOptions();
        var saved = await CreateImageOperation(document, resolved, conversionOptions)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("ODS", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<ExcelImageExportOptions> CreateImageOperation(
        OdsDocument document, ExcelImageExportOptions options, ExcelOpenDocumentConversionOptions? conversionOptions) {
        ArgumentNullException.ThrowIfNull(document);
        ExcelOpenDocumentConversionOptions? conversion = conversionOptions?.Clone();
        return new OfficeImageExportBatchOperation<ExcelImageExportOptions>(options, options.Format, options.FileConflict,
            (format, effective) => {
                var results = new List<OfficeImageExportResult>();
                ExportEach(document, format, effective, conversion, results.Add, CancellationToken.None);
                return results.AsReadOnly();
            },
            exportEach: (format, effective, consumer, token) => ExportEach(document, format, effective, conversion, consumer, token));
    }
}
