namespace OfficeIMO.Markdown.Pdf;

/// <summary>
/// Describes a Markdown to PDF export feature that was skipped or simplified.
/// </summary>
public sealed class MarkdownPdfExportWarning {
    /// <summary>Stable warning code for callers and wrappers.</summary>
    public string Code { get; }

    /// <summary>Markdown source area, block type, or path associated with the warning.</summary>
    public string Source { get; }

    /// <summary>Human-readable diagnostic message.</summary>
    public string Message { get; }

    /// <summary>Creates a Markdown PDF export warning.</summary>
    public MarkdownPdfExportWarning(string code, string source, string message)
        : this(code, source, message, OfficeIMO.OfficeConversionLossKind.Approximation) { }

    internal MarkdownPdfExportWarning(string code, string source, string message, OfficeIMO.OfficeConversionLossKind lossKind) {
        Code = string.IsNullOrWhiteSpace(code) ? "markdown-pdf-warning" : code;
        Source = source ?? string.Empty;
        Message = message ?? string.Empty;
        LossKind = lossKind;
    }

    // Typed fidelity impact carried into the shared conversion report.
    internal OfficeIMO.OfficeConversionLossKind LossKind { get; }

    /// <inheritdoc />
    public override string ToString() {
        return string.IsNullOrWhiteSpace(Source)
            ? Code + ": " + Message
            : Code + " [" + Source + "]: " + Message;
    }

    /// <summary>
    /// Converts this Markdown-specific warning to the shared PDF conversion warning contract.
    /// </summary>
    public OfficeIMO.Pdf.PdfConversionWarning ToConversionWarning() =>
        new OfficeIMO.Pdf.PdfConversionWarning("OfficeIMO.Markdown.Pdf", Code, Source, Message,
            OfficeIMO.Pdf.PdfConversionWarningSeverity.Warning, LossKind);
}
