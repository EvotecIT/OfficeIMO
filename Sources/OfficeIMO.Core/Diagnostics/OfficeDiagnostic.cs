using System.Collections.ObjectModel;

namespace OfficeIMO;

/// <summary>Severity of a diagnostic. Severity and fidelity loss are independent.</summary>
public enum OfficeDiagnosticSeverity {
    /// <summary>An informational observation.</summary>
    Information,
    /// <summary>An observation requiring review.</summary>
    Warning,
    /// <summary>An error recorded by a completed stage; operation failures still throw.</summary>
    Error
}

/// <summary>An immutable finding with a stable code and optional source location and format.</summary>
public sealed class OfficeDiagnostic : IOfficeDiagnostic {
    private static readonly IReadOnlyDictionary<string, string> NoDetails = new ReadOnlyDictionary<string, string>(new Dictionary<string, string>());

    /// <summary>Creates a finding. Set lossKind explicitly for approximation, omission or unassessed content; warnings alone do not imply loss.</summary>
    public OfficeDiagnostic(string code, OfficeDiagnosticSeverity severity, string message, string? location = null,
        string? format = null, OfficeConversionLossKind lossKind = OfficeConversionLossKind.None, IReadOnlyDictionary<string, string>? details = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(code);
        if (severity is not (OfficeDiagnosticSeverity.Information or OfficeDiagnosticSeverity.Warning or OfficeDiagnosticSeverity.Error))
            throw new ArgumentOutOfRangeException(nameof(severity));
        if (lossKind is not (OfficeConversionLossKind.None or OfficeConversionLossKind.Approximation
            or OfficeConversionLossKind.Omission or OfficeConversionLossKind.Failure or OfficeConversionLossKind.Unassessed))
            throw new ArgumentOutOfRangeException(nameof(lossKind));
        Code = code;
        Severity = severity;
        Message = message ?? throw new ArgumentNullException(nameof(message));
        Location = location;
        Format = format;
        LossKind = lossKind;
        Details = details is null || details.Count == 0 ? NoDetails
            : new ReadOnlyDictionary<string, string>(details.ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal));
    }
    /// <summary>Gets a stable catalog code, or an extension code supplied by a caller.</summary>
    public string Code { get; }
    /// <summary>Gets severity independently of fidelity loss.</summary>
    public OfficeDiagnosticSeverity Severity { get; }
    /// <summary>Gets a human-readable description.</summary>
    public string Message { get; }
    /// <summary>Gets a source part, page, sheet, span or other source location.</summary>
    public string? Location { get; }
    /// <summary>Gets the format or conversion stage that emitted the finding.</summary>
    public string? Format { get; }
    /// <summary>Gets the fidelity impact, including loss that does not raise warning severity.</summary>
    public OfficeConversionLossKind LossKind { get; }
    /// <summary>Gets additional machine-readable evidence by name, such as a retained path or a page number. Empty when there is none.</summary>
    public IReadOnlyDictionary<string, string> Details { get; }
}
