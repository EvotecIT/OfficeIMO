using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Printing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>Prints Word, Excel, PowerPoint, HTML, Markdown and the other formats OfficeIMO converts to PDF.</summary>
public static class PrintConversionExtensions {
    /// <summary>Converts the document to PDF and prints it. PDF and image files print without conversion.</summary>
    /// <param name="printers">Printer service that delivers the job.</param>
    /// <param name="path">File to print.</param>
    /// <param name="conversion">Conversion options, such as <see cref="OfficeOutputOptions.LossPolicy"/>.</param>
    /// <param name="printerName">Installed queue name or printer URI, or null for the default printer.</param>
    /// <param name="cancellationToken">Cancels conversion, composition or submission.</param>
    /// <exception cref="PrinterException">The document could not be printed.</exception>
    public static Task<PrintResult> PrintAsync(this IPrintService printers, string path, OfficeConversionOptions conversion, string? printerName = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(conversion);
        return printers.PrintAsync(PrintRequest.FromFile(path, printerName).WithConversion(conversion), cancellationToken);
    }

    /// <summary>Converts the request's document to PDF during preparation when it is not a PDF or image already.</summary>
    /// <param name="request">Request built from a file, or from a file's stream.</param>
    /// <param name="conversion">Conversion options, or null for the defaults. Later changes to them do not affect the request.</param>
    /// <returns>The same request.</returns>
    public static PrintRequest WithConversion(this PrintRequest request, OfficeConversionOptions? conversion = null) =>
        Convert(request, null, conversion);

    /// <summary>Converts the request's document from a named format, for streams whose contents do not identify it.</summary>
    /// <param name="request">Request built from a file or stream.</param>
    /// <param name="format">The document's format.</param>
    /// <param name="conversion">Conversion options, or null for the defaults. Later changes to them do not affect the request.</param>
    /// <returns>The same request.</returns>
    public static PrintRequest WithConversion(this PrintRequest request, OfficeDocumentFormat format, OfficeConversionOptions? conversion = null) {
        if (format == OfficeDocumentFormat.Unknown || !OfficeRuntimeCompatibility.IsDefined(format)) throw new ArgumentOutOfRangeException(nameof(format));
        return Convert(request, format, conversion);
    }

    /// <summary>Prints an open Word document with its unsaved changes. Keep it open and unchanged until preparation completes.</summary>
    /// <param name="document">Open document; it stays open and editable.</param>
    /// <param name="printerName">Installed queue name or printer URI, or null for the default printer.</param>
    /// <param name="conversion">Uses <see cref="OfficeConversionOptions.Word"/> and <see cref="OfficeOutputOptions.LossPolicy"/>.</param>
    public static PrintRequest ToPrintRequest(this WordDocument document, string? printerName = null, OfficeConversionOptions? conversion = null) {
        ArgumentNullException.ThrowIfNull(document);
        return Render(document.FilePath, printerName, conversion, (options, token) => document.ToPdfAsync(options.Word, token));
    }

    /// <summary>Prints an open workbook with its unsaved changes. Keep it open and unchanged until preparation completes.</summary>
    /// <param name="document">Open workbook; it stays open and editable.</param>
    /// <param name="printerName">Installed queue name or printer URI, or null for the default printer.</param>
    /// <param name="conversion">Uses <see cref="OfficeConversionOptions.Excel"/> and <see cref="OfficeOutputOptions.LossPolicy"/>.</param>
    public static PrintRequest ToPrintRequest(this ExcelDocument document, string? printerName = null, OfficeConversionOptions? conversion = null) {
        ArgumentNullException.ThrowIfNull(document);
        return Render(document.FilePath, printerName, conversion, (options, token) => document.ToPdfAsync(options.Excel, token));
    }

    /// <summary>Prints an open presentation with its unsaved changes. Keep it open and unchanged until preparation completes.</summary>
    /// <param name="document">Open presentation; it stays open and editable.</param>
    /// <param name="printerName">Installed queue name or printer URI, or null for the default printer.</param>
    /// <param name="conversion">Uses <see cref="OfficeConversionOptions.PowerPoint"/> and <see cref="OfficeOutputOptions.LossPolicy"/>.</param>
    public static PrintRequest ToPrintRequest(this PowerPointDocument document, string? printerName = null, OfficeConversionOptions? conversion = null) {
        ArgumentNullException.ThrowIfNull(document);
        return Render(document.FilePath, printerName, conversion, (options, token) => document.ToPdfAsync(options.PowerPoint, token));
    }

    private static PrintRequest Convert(PrintRequest request, OfficeDocumentFormat? format, OfficeConversionOptions? conversion) {
        ArgumentNullException.ThrowIfNull(request);
        if (request.Input.IsOpenDocument) throw new ArgumentException("An open document needs no conversion. Use ToPrintRequest for Word, Excel and PowerPoint documents.", nameof(request));
        OfficeConversionOptions options = conversion?.Clone() ?? new OfficeConversionOptions();
        string? name = request.Input.Name;
        // A named PDF is loaded as one, so its password and print permission still apply.
        bool always = format is not (null or OfficeDocumentFormat.Pdf);
        request.Input = request.Input.WithConverter((path, content, token) => ConvertAsync(path, content, format, name, options, token), always, options.MaxInputBytes);
        return request;
    }

    private static async Task<(PdfDocument Document, OfficeConversionReport? Report)> ConvertAsync(string? path, byte[]? content, OfficeDocumentFormat? format,
        string? name, OfficeConversionOptions options, CancellationToken token) {
        OfficeWorkflow.RegisterConversions();
        using var result = new MemoryStream();
        OfficeConversionReport report;
        if (path is not null) {
            // The path keeps the file's directory, so images next to it resolve whether or not the format is named.
            if (format is not null) options.SourceFormat = format;
            report = await OfficeConverter.ConvertAsync(path, result, OfficeDocumentFormat.Pdf, options, token).ConfigureAwait(false);
        } else {
            OfficeDocumentFormat source = format ?? options.SourceFormat
                ?? OfficeConverter.FormatForExtension(OfficeConverter.NormalizeSourceExtension(options.SourceExtension) ?? Path.GetExtension(options.SourceName ?? name));
            if (source == OfficeDocumentFormat.Unknown)
                throw new PrinterException(PrinterFailureReason.UnsupportedDocument, "The stream's format is not known. Name it with WithConversion(OfficeDocumentFormat).");
            using var input = new MemoryStream(content!, writable: false);
            report = await OfficeConverter.ConvertAsync(input, source, result, OfficeDocumentFormat.Pdf, options, token).ConfigureAwait(false);
        }
        result.Position = 0;
        return (await PdfDocument.LoadAsync(result, null, token).ConfigureAwait(false), report);
    }

    private static PrintRequest Render(string? path, string? printerName, OfficeConversionOptions? conversion,
        Func<OfficeConversionOptions, CancellationToken, Task<OfficeConversionResult<PdfDocument>>> render) {
        if (conversion?.Theme is not null) throw new NotSupportedException("A theme cannot be applied to an open document while printing. Apply it to the document first.");
        OfficeConversionOptions options = conversion?.Clone() ?? new OfficeConversionOptions();
        return new PrintRequest(PrintInput.FromRenderer(path, async token => {
            OfficeConversionResult<PdfDocument> rendered = await render(options, token).ConfigureAwait(false);
            try {
                if (options.LossPolicy == OfficeLossPolicy.Fail) rendered.ThrowIfLoss();
                return (rendered.Value, rendered.Report);
            } catch {
                rendered.Value.Dispose();
                throw;
            }
        }), printerName);
    }
}
