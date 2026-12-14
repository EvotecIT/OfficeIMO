namespace OfficeIMO.Project;

internal static class ProjectDiagnostics {
    internal static OfficeDiagnostic Create(string code, OfficeDiagnosticSeverity severity, string message, string? location, bool loss = false) =>
        Create(code, severity, message, location, loss ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.None);

    internal static OfficeDiagnostic Create(string code, OfficeDiagnosticSeverity severity, string message, string? location, OfficeConversionLossKind lossKind) =>
        new OfficeDiagnostic(code, severity, message, location, "OfficeIMO.Project",
            severity == OfficeDiagnosticSeverity.Error ? OfficeConversionLossKind.Failure : lossKind);
}

/// <summary>A snapshot of validation and fidelity findings for one project revision.</summary>
public sealed class ProjectReport : OfficeConversionReport {
    internal ProjectReport(long revision, IEnumerable<OfficeDiagnostic> diagnostics)
        : base("Project", "Project", diagnostics: diagnostics) {
        ModelRevision = revision;
    }

    /// <summary>The model revision assessed, not a promise about future mutations.</summary>
    public long ModelRevision { get; }

    /// <summary>True when a finding prevents the requested operation.</summary>
    public bool HasErrors => Diagnostics.Any(d => d.Severity == OfficeDiagnosticSeverity.Error);

    /// <summary>Throws with the first validation error when the model is inconsistent.</summary>
    /// <exception cref="OfficeLimitExceededException">The output is larger than <see cref="OfficeOutputOptions.MaxOutputBytes"/>.</exception>
    /// <exception cref="InvalidDataException">The model has any other error.</exception>
    public void ThrowIfErrors() {
        var error = Diagnostics.FirstOrDefault(d => d.Severity == OfficeDiagnosticSeverity.Error);
        if (error == null) return;
        if (error.Code is "PROJECT_OUTPUT_LIMIT" or "PROJECT_MPX_OUTPUT_LIMIT") throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create(Describe(error));
        throw new InvalidDataException(Describe(error));
    }

    /// <inheritdoc />
    protected override OfficeConversionException CreateLossException() {
        var losses = Diagnostics.Where(d => d.LossKind != OfficeConversionLossKind.None).ToArray();
        var first = losses.FirstOrDefault(d => d.LossKind == OfficeConversionLossKind.Failure)
            ?? losses.FirstOrDefault(d => d.LossKind == OfficeConversionLossKind.Omission) ?? losses[0];
        return new OfficeConversionException($"{Describe(first)} Review {losses.Length} loss findings in the project report.", this);
    }

    private static string Describe(OfficeDiagnostic diagnostic) =>
        $"{diagnostic.Code} at {diagnostic.Location}: {diagnostic.Message}";
}
