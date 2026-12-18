namespace OfficeIMO;

/// <summary>
/// The members every OfficeIMO diagnostic shares, so a host can log, filter or count diagnostics from any format the
/// same way. Format diagnostics add their own location and detail properties.
/// </summary>
public interface IOfficeDiagnostic {
    /// <summary>Stable machine-readable code.</summary>
    string Code { get; }

    /// <summary>How serious the condition is.</summary>
    OfficeDiagnosticSeverity Severity { get; }

    /// <summary>Human-readable description.</summary>
    string Message { get; }
}
