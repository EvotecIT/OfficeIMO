namespace OfficeIMO.IWork;

/// <summary>One bounded-reader or semantic-projection diagnostic.</summary>
public sealed class IWorkDiagnostic : IOfficeDiagnostic {
    internal IWorkDiagnostic(OfficeDiagnosticSeverity severity, string code, string message,
        string? entryPath = null, ulong? recordIdentifier = null,
        global::OfficeIMO.OfficeConversionLossKind? lossKind = null) {
        Severity = severity;
        Code = code;
        Message = message;
        EntryPath = entryPath;
        RecordIdentifier = recordIdentifier;
        LossKind = lossKind ?? ClassifyLoss(severity, code);
    }

    /// <summary>Gets the diagnostic severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }
    /// <summary>Gets the stable diagnostic code.</summary>
    public string Code { get; }
    /// <summary>Gets the human-readable diagnostic message.</summary>
    public string Message { get; }
    /// <summary>Gets the package entry associated with the diagnostic, when available.</summary>
    public string? EntryPath { get; }
    /// <summary>Gets the IWA object identifier associated with the diagnostic, when available.</summary>
    public ulong? RecordIdentifier { get; }
    /// <summary>Gets the fidelity category used by downstream acceptance policies.</summary>
    public global::OfficeIMO.OfficeConversionLossKind LossKind { get; }

    /// <inheritdoc />
    public override string ToString() => $"{Severity} {Code}: {Message}";

    private static global::OfficeIMO.OfficeConversionLossKind ClassifyLoss(
        OfficeDiagnosticSeverity severity, string code) {
        if (severity == OfficeDiagnosticSeverity.Information) {
            return global::OfficeIMO.OfficeConversionLossKind.None;
        }
        if (severity == OfficeDiagnosticSeverity.Error) {
            return global::OfficeIMO.OfficeConversionLossKind.Failure;
        }

        return code is "IWORK_TABLE_FORMULA_PARTIAL" or "IWORK_KEYNOTE_PPTX_PRECISION"
            or "IWORK_PAGES_DOCX_PRECISION" or "IWORK_NUMBERS_WORKSHEET_RENAMED"
            ? global::OfficeIMO.OfficeConversionLossKind.Approximation
            : global::OfficeIMO.OfficeConversionLossKind.Omission;
    }
}
