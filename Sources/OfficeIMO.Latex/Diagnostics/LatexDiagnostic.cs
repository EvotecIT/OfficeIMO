namespace OfficeIMO.Latex;

/// <summary>Source-located LaTeX parser or recovery diagnostic.</summary>
public sealed class LatexDiagnostic : IOfficeDiagnostic {
    internal LatexDiagnostic(string code, OfficeDiagnosticSeverity severity, string message, LatexSourceSpan span) {
        Code = code;
        Severity = severity;
        Message = message;
        Span = span;
    }

    /// <summary>Stable code.</summary>
    public string Code { get; }
    /// <summary>Severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }
    /// <summary>Message.</summary>
    public string Message { get; }
    /// <summary>Source span.</summary>
    public LatexSourceSpan Span { get; }
}
