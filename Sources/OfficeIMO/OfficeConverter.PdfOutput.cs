using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf;

namespace OfficeIMO;

public static partial class OfficeConverter {
    private static async Task<OfficeConversionReport> ConvertCapturedAsync(Stream input, Stream output,
        OfficeConversionOptions settings, CancellationToken token) {
        if (!settings.CompressPdfOutput) return await ConvertCapturedCoreAsync(input, output, settings, token).ConfigureAwait(false);
        if (FormatForExtension(Path.GetExtension(settings.TargetName)) != OfficeDocumentFormat.Pdf)
            throw new ArgumentException("PDF compression requires a PDF destination.", nameof(settings));
        var timer = Stopwatch.StartNew();
        string routeId = SelectRoute(settings).Id;
        PdfCreateOptions? creation = GetPdfCreationOptions(routeId, settings);
        if (Registrations.TryGetValue(routeId, out IOfficeConversionRoute? route) && route is IOfficeConversionOutputValidation owner)
            creation = owner.GetOutputCreationOptions(settings) ?? creation;
        PdfStandardEncryptionOptions? encryption = creation?.Encryption?.Clone();
        if (encryption != null) creation!.Encryption = null;
        OfficeConversionReport report = await ConvertCapturedCoreAsync(input, output, settings, token).ConfigureAwait(false);
        try {
        PdfOptimizationActionResult optimized = CompressPdfBytes(((MemoryStream)output).ToArray(), settings.MaxOutputBytes, null, token);
        report = new OfficeConversionReport(report.Source, report.Target, itemsWritten: report.ItemsWritten, elapsed: timer.Elapsed,
            diagnostics: report.Diagnostics.Concat(new[] { new OfficeDiagnostic(OfficeDiagnosticCodes.PdfOutputCompressed,
                OfficeDiagnosticSeverity.Information, "Verified lossless PDF compression completed; saved " + optimized.SavedBytes + " bytes.", format: "Pdf") }));
        byte[] bytes = optimized.Bytes;
        if (encryption != null) {
            PdfSecurityMutationResult encrypted = PdfSecurityEditor.Encrypt(bytes, encryption,
                maximumOutputBytes: settings.MaxOutputBytes, cancellationToken: token);
            if (!encrypted.PreservationReport.IsPreserved) throw new InvalidOperationException("PDF encryption did not preserve the converted document.");
            bytes = encrypted.Pdf;
        }
        token.ThrowIfCancellationRequested();
        output.Position = 0;
        output.SetLength(0);
        await output.WriteAsync(bytes, 0, bytes.Length, token).ConfigureAwait(false);
        return new OfficeConversionReport(report.Source, report.Target, itemsWritten: report.ItemsWritten, elapsed: timer.Elapsed,
            diagnostics: report.Diagnostics);
        } catch (Exception error) when (error is not OperationCanceledException and not OfficeConversionException and not OutOfMemoryException and not StackOverflowException) {
            throw new OfficeConversionException(error.Message, report, error);
        }
    }

    private static PdfCreateOptions? GetPdfCreationOptions(string id, OfficeConversionOptions settings) => id switch {
        "doc-pdf" or "docx-pdf" => settings.WordPdf?.PdfOptions,
        "xls-pdf" or "xlsb-pdf" or "xlsx-pdf" => settings.ExcelPdf?.PdfOptions,
        "ppt-pdf" or "pptx-pdf" => settings.PowerPointPdf?.PdfOptions,
        "notebook-pdf" or "notebook-source-pdf" => settings.JupyterPdf?.MarkdownOptions.PdfOptions,
        "markdown-pdf" => settings.MarkdownPdf?.PdfOptions,
        "html-pdf" => settings.HtmlPdf?.PdfOptions,
        "epub-pdf" when settings.OutputProfile != OfficeConversionProfile.TextOnly => settings.HtmlPdf?.PdfOptions,
        "txt-pdf" => settings.PlainTextPdf?.PdfOptions,
        "email-pdf" when settings.OutputProfile != OfficeConversionProfile.TextOnly => settings.EmailPdf?.HtmlPdfOptions.PdfOptions,
        "email-pdf" or "epub-pdf" or "reader-visio-pdf" => settings.ReaderPdf?.PdfOptions,
        _ => null
    };

    internal static PdfOptimizationActionResult CompressPdfBytes(byte[] bytes, long maximumOutputBytes,
        PdfLoadOptions? readOptions, CancellationToken token) {
        var compression = PdfOptimizationOptions.Create(PdfOptimizationProfile.MaximumCompression);
        compression.KeepOriginalWhenNotSmaller = true;
        compression.MaxOutputBytes = maximumOutputBytes;
        using var document = PdfDocument.LoadOwned(bytes, readOptions, token);
        PdfOptimizationActionResult optimized = document.Optimization.Apply(compression, cancellationToken: token);
        if (!optimized.PreservationReport.IsPreserved)
            throw new InvalidOperationException("PDF compression did not preserve the converted document.");
        return optimized;
    }
}
