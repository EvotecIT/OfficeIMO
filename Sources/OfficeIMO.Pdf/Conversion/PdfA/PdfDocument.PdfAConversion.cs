#pragma warning disable RS0026 // Path and stream destinations share the save name and its optional parameters, as PdfDocument.Save does.
namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>
    /// Converts this PDF to PDF/A-2b, 2u, 3b, 3u, 4 or 4f, as <see cref="PdfAExportOptions.Profile"/> selects (PDF/A-2b by
    /// default), and returns the converted document. Conversion fixes what it can without moving anything on the page;
    /// <see cref="OfficeOutputOptions.OnReport"/> receives the <see cref="PdfAConversionReport"/> listing every change. When
    /// something cannot be made compliant without changing the content, it throws <see cref="PdfAConversionException"/> listing
    /// every violation by object. An encrypted PDF must have been loaded with its owner password in <see cref="PdfLoadOptions.Password"/>.
    /// </summary>
    public PdfDocument ToPdfA(PdfAExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeIMO.Core.Internal.OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            PdfAConversionOutput output = ConvertPdfA(options, cancellationToken);
            report = output.Report;
            return LoadSnapshot(output.Bytes);
        });

    /// <summary>Converts this PDF to PDF/A on the thread pool, returning the converted document and its report together.</summary>
    public async Task<OfficeConversionResult<PdfDocument>> ToPdfAAsync(PdfAExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = options?.Clone();
        PdfAConversionOutput output = await Task.Run(() => ConvertPdfA(options, cancellationToken), cancellationToken).ConfigureAwait(false);
        return new OfficeConversionResult<PdfDocument>(LoadSnapshot(output.Bytes), output.Report);
    }

    /// <summary>
    /// Converts this PDF to PDF/A and writes it to <paramref name="path"/>. Throws <see cref="PdfAConversionException"/>
    /// listing every violation, without creating the file, when the source cannot be converted without changing its content.
    /// <see cref="OfficeOutputOptions.FileConflict"/> decides what happens to an existing file. The report names the written file.
    /// </summary>
    public PdfAConversionReport SaveAsPdfA(string path, PdfAExportOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNullOrWhiteSpace(path, nameof(path));
        // FileConflict Fail refuses an existing file before converting.
        PdfConversionEvidence.ValidateDestination(path, options?.FileConflict ?? OfficeFileConflictPolicy.Replace);
        byte[] pdf = ConvertPdfA(options, cancellationToken, out PdfAConversionReport report);
        return (PdfAConversionReport)OfficeIMO.Core.Internal.OfficeConversionOutput.SaveStreamed(path, options ?? new PdfAExportOptions(), stream => {
            OfficeIMO.Core.Internal.OfficeStreamWriter.CopyBytes(stream, pdf, cancellationToken);
            return report;
        }, cancellationToken);
    }

    /// <summary>
    /// Converts this PDF to PDF/A and writes it to a caller-owned stream. Throws <see cref="PdfAConversionException"/> listing
    /// every violation, without writing to the stream, when the source cannot be converted without changing its content.
    /// </summary>
    public PdfAConversionReport SaveAsPdfA(Stream stream, PdfAExportOptions? options = null, CancellationToken cancellationToken = default) {
        ValidatePdfADestination(stream);
        byte[] pdf = ConvertPdfA(options, cancellationToken, out PdfAConversionReport report);
        OfficeIMO.Core.Internal.OfficeStreamWriter.WriteAllBytes(stream, pdf, cancellationToken);
        return report;
    }

    /// <summary>Converts this PDF to PDF/A on the thread pool and writes it to <paramref name="path"/>; see <see cref="SaveAsPdfA(string, PdfAExportOptions?, CancellationToken)"/>.</summary>
    public async Task<PdfAConversionReport> SaveAsPdfAAsync(string path, PdfAExportOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNullOrWhiteSpace(path, nameof(path));
        options = options?.Clone();
        PdfConversionEvidence.ValidateDestination(path, options?.FileConflict ?? OfficeFileConflictPolicy.Replace);
        PdfAConversionOutput output = await Task.Run(() => ConvertPdfA(options, cancellationToken), cancellationToken).ConfigureAwait(false);
        byte[] pdf = output.Bytes;
        return (PdfAConversionReport)await OfficeIMO.Core.Internal.OfficeConversionOutput.SaveAsync(output.Report, path, pdf, options ?? new PdfAExportOptions(), cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Converts this PDF to PDF/A on the thread pool and writes it to a caller-owned stream; see <see cref="SaveAsPdfA(Stream, PdfAExportOptions?, CancellationToken)"/>.</summary>
    public async Task<PdfAConversionReport> SaveAsPdfAAsync(Stream stream, PdfAExportOptions? options = null, CancellationToken cancellationToken = default) {
        ValidatePdfADestination(stream);
        options = options?.Clone();
        PdfAConversionOutput output = await Task.Run(() => ConvertPdfA(options, cancellationToken), cancellationToken).ConfigureAwait(false);
        byte[] pdf = output.Bytes;
        await OfficeIMO.Core.Internal.OfficeStreamWriter.WriteAllBytesAsync(stream, pdf, cancellationToken).ConfigureAwait(false);
        return output.Report;
    }

    private static void ValidatePdfADestination(Stream stream) {
        Guard.NotNull(stream, nameof(stream));
        if (!stream.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(stream));
    }

    private byte[] ConvertPdfA(PdfAExportOptions? options, CancellationToken cancellationToken, out PdfAConversionReport report) {
        PdfAConversionOutput output = ConvertPdfA(options, cancellationToken);
        report = output.Report;
        return output.Bytes;
    }

    /// <summary>Converts with the limits the options set; a refusal is returned in the output, not thrown.</summary>
    internal PdfAConversionOutput ConvertPdfA(PdfAExportOptions? options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfAExportOptions effective = options ?? new PdfAExportOptions();
        PdfAConversionOutput result = PdfAConverter.Convert(GetBytesForOperation(cancellationToken), ReadOptions, effective, cancellationToken);
        if (result.Succeeded) {
            if (effective.LossPolicy == OfficeLossPolicy.Fail) result.Report.ThrowIfLoss();
            long length = result.Length;
            if (length > effective.MaxOutputBytes) {
                throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The PDF/A output is " + length.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    + " bytes, more than MaxOutputBytes (" + effective.MaxOutputBytes.ToString(System.Globalization.CultureInfo.InvariantCulture) + ") allows.", effective.MaxOutputBytes, length);
            }
        }
        return result;
    }
}
