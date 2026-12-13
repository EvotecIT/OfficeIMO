using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.PowerPoint.Pdf;
using System.Text;

namespace OfficeIMO.Workflows;

public sealed partial class PrintRequest {
    internal sealed record Source(string Identity, OfficeDocumentFormat Format, Stream? Stream = null,
        PdfDocument? Document = null, string? Text = null,
        Func<OfficeConversionOptions, CancellationToken, Task<OfficeConversionResult<PdfDocument>>>? Render = null);
    internal Source? Input { get; private init; }

    /// <summary>Prints a file using the same options as a request built from a layout and delivery settings.</summary>
    public static PrintRequest FromFile(string path, string printerName) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return Create(path, printerName, null);
    }

    /// <summary>Reads a caller-owned document during preparation. Seekable inputs are read from the beginning and restored. Forward-only inputs are consumed once.</summary>
    public static PrintRequest FromStream(Stream stream, OfficeDocumentFormat format, string printerName) {
        ArgumentNullException.ThrowIfNull(stream);
        if (format == OfficeDocumentFormat.Unknown || !Enum.IsDefined(typeof(OfficeDocumentFormat), format))
            throw new ArgumentOutOfRangeException(nameof(format));
        return CreateStream(stream, format, printerName);
    }

    /// <summary>Reads a caller-owned PDF stream. Set Layout.PdfPassword for protected input.</summary>
    public static PrintRequest FromPdf(Stream stream, string printerName) => FromStream(stream, OfficeDocumentFormat.Pdf, printerName);

    /// <summary>Reads one caller-owned JPEG or PNG stream, identified by its contents.</summary>
    public static PrintRequest FromImage(Stream stream, string printerName) {
        ArgumentNullException.ThrowIfNull(stream);
        return CreateStream(stream, OfficeDocumentFormat.Unknown, printerName);
    }

    /// <summary>Converts plain text through the standard text to PDF route.</summary>
    public static PrintRequest FromText(string text, string printerName) {
        ArgumentNullException.ThrowIfNull(text);
        const string name = "memory://print/document.txt";
        return Create(name, printerName, new Source(name, OfficeDocumentFormat.Text, Text: text));
    }

    /// <summary>Composes a live PDF without closing it. Keep the document open and unchanged until preparation completes.</summary>
    public static PrintRequest FromDocument(PdfDocument document, string printerName) {
        ArgumentNullException.ThrowIfNull(document);
        const string name = "memory://print/document.pdf";
        return Create(name, printerName, new Source(name, OfficeDocumentFormat.Pdf, Document: document));
    }

    /// <summary>Renders an open Word document during preparation using Conversion.Word and the loss policy.</summary>
    public static PrintRequest FromDocument(Word.WordDocument document, string printerName) {
        ArgumentNullException.ThrowIfNull(document);
        const string name = "memory://print/document.docx";
        return Create(name, printerName, new Source(name, OfficeDocumentFormat.Word,
            Render: (options, token) => document.ToPdfAsync(options.Word, token)));
    }

    /// <summary>Renders an open workbook during preparation using Conversion.Excel and the loss policy.</summary>
    public static PrintRequest FromDocument(Excel.ExcelDocument document, string printerName) {
        ArgumentNullException.ThrowIfNull(document);
        const string name = "memory://print/document.xlsx";
        return Create(name, printerName, new Source(name, OfficeDocumentFormat.Excel,
            Render: (options, token) => document.ToPdfAsync(options.Excel, token)));
    }

    /// <summary>Renders an open presentation during preparation using Conversion.PowerPoint and the loss policy.</summary>
    public static PrintRequest FromDocument(PowerPoint.PowerPointDocument document, string printerName) {
        ArgumentNullException.ThrowIfNull(document);
        const string name = "memory://print/document.pptx";
        return Create(name, printerName, new Source(name, OfficeDocumentFormat.PowerPoint,
            Render: (options, token) => document.ToPdfAsync(options.PowerPoint, token)));
    }

    private static PrintRequest CreateStream(Stream stream, OfficeDocumentFormat format, string printerName) {
        string name = stream is FileStream file ? file.Name : "memory://print/" + (format == OfficeDocumentFormat.Unknown ? "image" : format.ToString());
        return Create(name, printerName, new Source(name, format, stream));
    }

    private static PrintRequest Create(string name, string printerName, Source? source) => new() {
        Layout = new PrintPlanRequest { InputPath = name },
        Delivery = new PrintDeliveryOptions { PrinterName = printerName },
        Input = source
    };

    internal async Task<(PdfDocument Document, OfficeConversionReport? Report)> OpenInputAsync(
        PrintPlanRequest plan, PrintJobOptions options, CancellationToken token) {
        string path = plan.InputPath;
        string extension = Path.GetExtension(path).ToLowerInvariant();
        bool pdf = Input == null ? extension == ".pdf" : Input.Format == OfficeDocumentFormat.Pdf;
        bool image = Input == null ? extension is ".jpg" or ".jpeg" or ".png" : Input.Format == OfficeDocumentFormat.Unknown;
        if (plan.PdfPassword != null && (!pdf || Input?.Document != null))
            throw new ArgumentException("PdfPassword applies only to PDF files and streams.");
        if ((Input?.Document != null || Input?.Render != null) && Conversion?.Theme != null)
            throw new NotSupportedException("Conversion.Theme cannot be applied to an open document. Apply the theme before printing.");
        if (Input?.Document is { } live) return (live, null);

        var load = new PdfLoadOptions { Password = plan.PdfPassword, PermissionPolicy = plan.PermissionPolicy };
        if (Input == null && pdf) return (await PdfDocument.LoadAsync(path, load, token).ConfigureAwait(false), null);
        long limit = options.MaximumContentBytes;
        if (limit <= 0 || limit > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(options.MaximumContentBytes));
        var conversion = pdf || image ? null : Conversion?.Clone() ?? new OfficeConversionOptions();
        if (Input?.Render is { } render) {
            var rendered = await render(conversion!, token).ConfigureAwait(false);
            try {
                if (conversion!.LossPolicy == OfficeLossPolicy.Fail) rendered.ThrowIfLoss();
                return (rendered.Value, rendered.Report);
            } catch {
                rendered.Value.Dispose();
                throw;
            }
        }
        limit = Math.Min(limit, image ? new PdfImageImportOptions().MaxEncodedImageBytes
            : pdf ? load.Limits.MaxInputBytes : conversion!.MaxInputBytes);
        byte[]? bytes = null;
        if (Input?.Stream is { } stream) {
            bytes = await OfficeStreamReader.ReadAllBytesAsync(stream, token, limit).ConfigureAwait(false);
        } else if (Input?.Text is { } text) {
            if (Encoding.UTF8.GetByteCount(text) > limit) throw new InvalidDataException("Text exceeds the print content limit.");
            bytes = Encoding.UTF8.GetBytes(text);
        } else if (image) {
            using var file = File.OpenRead(path);
            bytes = await OfficeStreamReader.ReadAllBytesAsync(file, token, limit).ConfigureAwait(false);
        }
        token.ThrowIfCancellationRequested();
        if (image) return (ImagePage(bytes!, options.MaximumPixelsPerImage, token), null);
        using var source = bytes == null ? null : new MemoryStream(bytes, writable: false);
        if (pdf) return (await PdfDocument.LoadAsync(source!, load, token).ConfigureAwait(false), null);

        OfficeWorkflow.RegisterConversions();
        using var result = new MemoryStream();
        var report = source == null
            ? await OfficeConverter.ConvertAsync(path, result, OfficeDocumentFormat.Pdf, conversion, token).ConfigureAwait(false)
            : await OfficeConverter.ConvertAsync(source, Input!.Format, result, OfficeDocumentFormat.Pdf, conversion, token).ConfigureAwait(false);
        result.Position = 0;
        return (await PdfDocument.LoadAsync(result, null, token).ConfigureAwait(false), report);
    }

    private static PdfDocument ImagePage(byte[] bytes, long maximumPixels, CancellationToken token) {
        if (!OfficeImageReader.TryIdentifyByContent(bytes, null, out var info) ||
            info.Format is not (OfficeImageFormat.Jpeg or OfficeImageFormat.Png))
            throw new InvalidDataException("Expected a PNG or JPEG image.");
        if ((long)info.Width * info.Height > maximumPixels)
            throw new InvalidDataException("Image exceeds the print pixel limit.");
        return PdfDocument.CreateFromImages([new PdfImageDocumentSource(bytes)], new PdfImageImportOptions(), token);
    }
}
