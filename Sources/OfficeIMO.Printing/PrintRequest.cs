using OfficeIMO.Pdf;

namespace OfficeIMO.Printing;

/// <summary>A document to print, with its sheet layout and delivery settings.</summary>
/// <remarks>Prints PDF, XPS, PNG and JPEG. The <c>OfficeIMO.Workflows</c> package adds <c>WithConversion()</c>, which prints Word, Excel, PowerPoint,
/// HTML, Markdown and the other formats OfficeIMO converts to PDF.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class PrintRequest {
    private PrintLayoutOptions _layout = new();
    private PrintDeliveryOptions _delivery;

    internal PrintRequest(PrintInput input, string? printerName) {
        Input = input;
        _delivery = new PrintDeliveryOptions { PrinterName = printerName };
    }

    internal PrintInput Input { get; set; }

    /// <summary>Paper, margins, page selection and scaling.</summary>
    public PrintLayoutOptions Layout {
        get => _layout;
        set => _layout = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Printer, copies and device settings.</summary>
    public PrintDeliveryOptions Delivery {
        get => _delivery;
        set => _delivery = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Resource limits for the composed job, or null for the defaults.</summary>
    public PrintJobOptions? JobOptions { get; set; }

    /// <summary>Password of a protected PDF file or stream.</summary>
    public string? PdfPassword { get; set; }

    /// <summary>Whether a PDF opened with its user password must allow printing.</summary>
    public PdfPermissionPolicy PermissionPolicy { get; set; } = PdfPermissionPolicy.Enforce;

    /// <summary>Prints a file, recognized by its contents.</summary>
    /// <param name="path">File to print.</param>
    /// <param name="printerName">Installed queue name or printer URI, or null for the default printer.</param>
    public static PrintRequest FromFile(string path, string? printerName = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return new PrintRequest(PrintInput.FromFile(Path.GetFullPath(path)), printerName);
    }

    /// <summary>Prints a stream, recognized by its contents. Seekable streams are read from the beginning and restored; others are read once.</summary>
    /// <param name="stream">Stream to read during preparation; it stays open.</param>
    /// <param name="printerName">Installed queue name or printer URI, or null for the default printer.</param>
    public static PrintRequest FromStream(Stream stream, string? printerName = null) {
        ArgumentNullException.ThrowIfNull(stream);
        return new PrintRequest(PrintInput.FromStream(stream), printerName);
    }
}

/// <summary>Builds print requests from open documents.</summary>
public static class PdfPrintExtensions {
    /// <summary>Prints an open PDF without closing it. Keep it unchanged until preparation completes.</summary>
    /// <param name="document">Open PDF document.</param>
    /// <param name="printerName">Installed queue name or printer URI, or null for the default printer.</param>
    public static PrintRequest ToPrintRequest(this PdfDocument document, string? printerName = null) {
        ArgumentNullException.ThrowIfNull(document);
        return new PrintRequest(PrintInput.FromDocument(document), printerName);
    }
}

/// <summary>The accepted job together with what conversion and composition reported.</summary>
public sealed class PrintResult {
    internal PrintResult(PrintSubmission submission, PrintContentKind contentKind, IReadOnlyList<string> diagnostics, OfficeConversionReport? conversion) {
        Submission = submission;
        ContentKind = contentKind;
        Diagnostics = diagnostics;
        Conversion = conversion;
    }

    /// <summary>The queue's acceptance receipt. Acceptance is not completion; follow the job with <c>WaitForJobAsync</c>.</summary>
    public PrintSubmission Submission { get; }
    /// <summary>Whether the sheets were composed as vector content or raster images.</summary>
    public PrintContentKind ContentKind { get; }
    /// <summary>Notes from composing the sheets, such as why vector content was unavailable.</summary>
    public IReadOnlyList<string> Diagnostics { get; }
    /// <summary>The conversion's fidelity report, or null when the document was printed without conversion.</summary>
    public OfficeConversionReport? Conversion { get; }
}
