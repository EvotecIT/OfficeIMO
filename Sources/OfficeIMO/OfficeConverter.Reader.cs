using System.Diagnostics;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Email;
using OfficeIMO.Reader.Epub;
using OfficeIMO.Reader.Pdf;
using OfficeIMO.Reader.Visio;

namespace OfficeIMO;

public static partial class OfficeConverter {
    internal static OfficeDocumentReader CaptureReader(OfficeConversionOptions options) => new OfficeDocumentReaderBuilder()
        .AddEmailHandler(options.ReaderEmail).AddEpubHandler(options.ReaderEpub == null ? null : new OfficeIMO.Reader.Epub.ReaderEpubOptions { LoadOptions = options.ReaderEpub }).AddVisioHandler(options.ReaderVisio).Build();

    private static async Task<OfficeConversionReport> ConvertReaderPdfAsync(Stream source, Stream destination,
        OfficeConversionOptions options, CancellationToken token) {
        var timer = Stopwatch.StartNew();
        OfficeDocumentReader reader = options.ReaderPipeline ?? CaptureReader(options);
        ReaderOptions reading = DocumentReaderEngine.NormalizeOptions(options.Reader);
        reading.MaxInputBytes = Math.Min(reading.MaxInputBytes ?? long.MaxValue, options.MaxInputBytes);
        reading.OpenPassword = options.SourcePassword ?? reading.OpenPassword;
        OfficeDocumentReadResult normalized = reader.ReadDocument(source, options.SourceName!, reading, token);
        PdfDocumentConversionResult converted = normalized.ToPdfDocumentResult(options.ReaderPdf, token);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = options.LossPolicy == OfficeLossPolicy.Fail || options.ReaderPdf?.LossPolicy == OfficeLossPolicy.Fail
            ? await PdfConversionEvidence.SaveLosslessAsync(converted, options.SourceName!, destination, timer, token).ConfigureAwait(false)
            : await PdfConversionEvidence.RunOutputAsync(converted, options.SourceName!, () => converted.SaveAsync(destination, token)).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(options.SourceName!, saved.ConversionReports,
            elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    // Renders the styled message (header block, body, attachment list, inline images) through the HTML-to-PDF engine.
    private static async Task<OfficeConversionReport> ConvertEmailPdfAsync(Stream source, Stream destination,
        OfficeConversionOptions options, CancellationToken token) {
        OfficeIMO.Email.EmailDocument message = OfficeIMO.Email.EmailDocument.Load(source,
            new OfficeIMO.Email.EmailLoadOptions { MaxInputBytes = options.MaxInputBytes }, token);
        OfficeIMO.Email.EmailPdfExportOptions rendering = options.EmailPdf?.Clone() ?? new();
        if (options.LossPolicy == OfficeLossPolicy.Fail) rendering.LossPolicy = OfficeLossPolicy.Fail;
        return await OfficeIMO.Email.EmailImageExportExtensions.SaveAsPdfAsync(message, destination, rendering, token).ConfigureAwait(false);
    }
}
