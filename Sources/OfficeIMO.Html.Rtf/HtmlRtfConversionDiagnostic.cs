namespace OfficeIMO.Html;

/// <summary>
/// Describes skipped, degraded, or otherwise notable content observed during HTML/RTF conversion.
/// </summary>
public sealed class HtmlRtfConversionDiagnostic : IOfficeDiagnostic {
    /// <summary>
    /// Creates a conversion diagnostic.
    /// </summary>
    /// <param name="code">Stable diagnostic code.</param>
    /// <param name="message">Human-readable message.</param>
    /// <param name="severity">Diagnostic severity.</param>
    /// <param name="source">Optional HTML/resource source associated with the diagnostic.</param>
    /// <param name="detail">Optional low-level detail, such as an exception type or status text.</param>
    /// <param name="action">Explicit fidelity action taken for the affected content.</param>
    public HtmlRtfConversionDiagnostic(
        string code,
        string message,
        OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Warning,
        string? source = null,
        string? detail = null,
        RtfConversionAction? action = null) {
        Code = code ?? throw new ArgumentNullException(nameof(code));
        Message = message ?? throw new ArgumentNullException(nameof(message));
        Severity = severity;
        Source = source;
        Detail = detail;
        Action = action ?? (severity == OfficeDiagnosticSeverity.Information
            ? RtfConversionAction.Preserved
            : RtfConversionAction.Omitted);
    }

    /// <summary>
    /// Stable diagnostic code.
    /// </summary>
    public string Code { get; }

    /// <summary>
    /// Human-readable diagnostic message.
    /// </summary>
    public string Message { get; }

    /// <summary>
    /// Diagnostic severity.
    /// </summary>
    public OfficeDiagnosticSeverity Severity { get; }

    /// <summary>
    /// Optional HTML/resource source associated with the diagnostic.
    /// </summary>
    public string? Source { get; }

    /// <summary>
    /// Optional low-level detail, such as an exception type or status text.
    /// </summary>
    public string? Detail { get; }

    /// <summary>Explicit fidelity action taken for the affected content.</summary>
    public RtfConversionAction Action { get; }
}
