namespace OfficeIMO.AsciiDoc;

/// <summary>A source-located AsciiDoc parser or writer diagnostic.</summary>
public sealed class AsciiDocDiagnostic : IOfficeDiagnostic {
    internal AsciiDocDiagnostic(string code, OfficeDiagnosticSeverity severity, string message, AsciiDocSourceSpan span) {
        Code = code ?? throw new ArgumentNullException(nameof(code));
        Severity = severity;
        Message = message ?? throw new ArgumentNullException(nameof(message));
        Span = span;
    }

    /// <summary>Stable diagnostic code.</summary>
    public string Code { get; }

    /// <summary>Diagnostic severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }

    /// <summary>Human-readable explanation.</summary>
    public string Message { get; }

    /// <summary>Relevant source range.</summary>
    public AsciiDocSourceSpan Span { get; }

    /// <inheritdoc />
    public override string ToString() => $"{Code} {Severity}: {Message} ({Span})";
}
