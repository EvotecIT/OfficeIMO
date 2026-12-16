namespace OfficeIMO.Email;

/// <summary>One format-native validation finding.</summary>
public sealed class ContentLineValidationIssue {
    internal ContentLineValidationIssue(string code, string message, OfficeDiagnosticSeverity severity,
        string? componentName = null, string? propertyName = null) {
        Code = code;
        Message = message;
        Severity = severity;
        ComponentName = componentName;
        PropertyName = propertyName;
    }

    /// <summary>Stable machine-readable issue code.</summary>
    public string Code { get; }
    /// <summary>Human-readable explanation.</summary>
    public string Message { get; }
    /// <summary>Issue severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }
    /// <summary>Associated component, when applicable.</summary>
    public string? ComponentName { get; }
    /// <summary>Associated property, when applicable.</summary>
    public string? PropertyName { get; }
}
