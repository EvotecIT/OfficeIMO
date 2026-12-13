#pragma warning disable RS0026 // The required first parameter keeps the overloads unambiguous.
using OfficeIMO.Core.Internal;
using System.Diagnostics;

namespace OfficeIMO.Pdf;

/// <summary>Converts ordered image sources into PDF pages.</summary>
public static partial class PdfImageConverterExtensions {
    /// <summary>Converts each image to a PDF page in caller order.</summary>
    public static PdfDocument ToPdf(this IEnumerable<PdfImageDocumentSource> images, ImagePdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => images.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts ordered images and returns completed rendering findings.</summary>
    internal static PdfDocument ToPdf(this IEnumerable<PdfImageDocumentSource> images, ImagePdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ImagePdfExportOptions operation = ImagePdfExportOptions.CreateEffective(options);
        return CompleteImageModel(() => PdfDocument.CreateFromImages(images, operation, cancellationToken),
            operation, cancellationToken, out report);
    }

    /// <summary>Returns the PDF model and completed rendering report together.</summary>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this IEnumerable<PdfImageDocumentSource> images,
        ImagePdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ImagePdfExportOptions operation = ImagePdfExportOptions.CreateEffective(options);
        return await Task.Run(() => {
            PdfDocument value = images.ToPdf(operation, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<PdfDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes ordered image pages to a file and returns completed conversion findings.</summary>
    public static OfficeConversionReport SaveAsPdf(this IEnumerable<PdfImageDocumentSource> images, string path,
        ImagePdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ImagePdfExportOptions operation = ImagePdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, operation.FileConflict);
        cancellationToken.ThrowIfCancellationRequested();
        return SaveImages(() => PdfDocument.CreateFromImages(images, operation, cancellationToken),
            (conversion, timer) => PdfConversionEvidence.SaveToPath(conversion, "Image", path, operation, timer, cancellationToken), cancellationToken);
    }

    /// <summary>Writes ordered image pages to a file and returns completed conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this IEnumerable<PdfImageDocumentSource> images, string path,
        ImagePdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ImagePdfExportOptions operation = ImagePdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, operation.FileConflict);
        cancellationToken.ThrowIfCancellationRequested();
        return await SaveImagesAsync(() => PdfDocument.CreateFromImages(images, operation, cancellationToken),
            (conversion, timer) => PdfConversionEvidence.SaveToPathAsync(conversion, "Image", path, operation, timer, cancellationToken), cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes ordered image pages to a caller-owned stream and returns completed conversion findings.</summary>
    public static OfficeConversionReport SaveAsPdf(this IEnumerable<PdfImageDocumentSource> images, Stream stream,
        ImagePdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        cancellationToken.ThrowIfCancellationRequested();
        ImagePdfExportOptions operation = ImagePdfExportOptions.CreateEffective(options);
        return SaveImages(() => PdfDocument.CreateFromImages(images, operation, cancellationToken),
            (conversion, timer) => PdfConversionEvidence.SaveToStream(conversion, "Image", stream, operation, timer, cancellationToken), cancellationToken);
    }

    /// <summary>Writes ordered image pages to a caller-owned stream and returns completed conversion findings.</summary>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this IEnumerable<PdfImageDocumentSource> images, Stream stream,
        ImagePdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        cancellationToken.ThrowIfCancellationRequested();
        ImagePdfExportOptions operation = ImagePdfExportOptions.CreateEffective(options);
        return await SaveImagesAsync(() => PdfDocument.CreateFromImages(images, operation, cancellationToken),
            (conversion, timer) => PdfConversionEvidence.SaveToStreamAsync(conversion, "Image", stream, operation, timer, cancellationToken), cancellationToken).ConfigureAwait(false);
    }
}
