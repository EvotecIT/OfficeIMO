#pragma warning disable RS0026 // Path and stream destinations share the save name and its optional parameters, as PdfDocument.Save does.
namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>
    /// Converts this PDF to PDF/A-2b, 2u, 3b, 3u, 4 or 4f, as <see cref="PdfAConversionOptions.Profile"/> selects (PDF/A-2b by
    /// default). Conversion fixes what it can without moving anything on the page and reports every change. When something
    /// cannot be made compliant without changing the content, nothing is produced and the result lists every violation by
    /// object. An encrypted PDF must have been loaded with its owner password in <see cref="PdfLoadOptions.Password"/>.
    /// </summary>
    public PdfAConversionResult ConvertToPdfA(PdfAConversionOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfAConversionOptions effective = options ?? new PdfAConversionOptions();
        PdfAConversionResult result = PdfAConverter.Convert(GetBytesForOperation(cancellationToken), ReadOptions, effective, cancellationToken);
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

    /// <summary>
    /// Converts this PDF to PDF/A and writes it to <paramref name="path"/>. Throws <see cref="PdfAConversionException"/>
    /// listing every violation, without creating the file, when the source cannot be converted without changing its content.
    /// <see cref="OfficeOutputOptions.FileConflict"/> decides what happens to an existing file. The report names the written file.
    /// </summary>
    public PdfAConversionReport SaveAsPdfA(string path, PdfAConversionOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        Guard.NotNullOrWhiteSpace(path, nameof(path));
        // FileConflict Fail refuses an existing file before converting.
        OfficeFileConflictPolicy conflict = options?.FileConflict ?? OfficeFileConflictPolicy.Replace;
        PdfConversionEvidence.ValidateDestination(path, conflict);
        PdfAConversionResult result = ConvertToPdfA(options, cancellationToken);
        _ = result.Bytes;
        return (PdfAConversionReport)OfficeIMO.Core.Internal.OfficeConversionOutput.SaveStreamed(path, options ?? new PdfAConversionOptions(), stream => {
            OfficeIMO.Core.Internal.OfficeStreamWriter.CopyBytes(stream, result.Bytes, cancellationToken);
            return result.Report;
        }, cancellationToken);
    }

    /// <summary>
    /// Converts this PDF to PDF/A and writes it to a caller-owned stream. Throws <see cref="PdfAConversionException"/> listing
    /// every violation, without writing to the stream, when the source cannot be converted without changing its content.
    /// </summary>
    public PdfAConversionReport SaveAsPdfA(Stream stream, PdfAConversionOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        Guard.NotNull(stream, nameof(stream));
        if (!stream.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(stream));
        PdfAConversionResult result = ConvertToPdfA(options, cancellationToken);
        result.Save(stream, cancellationToken);
        return result.Report;
    }
}