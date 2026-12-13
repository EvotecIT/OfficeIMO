namespace OfficeIMO.Workflows;

/// <summary>Builds workflow findings. <see cref="OfficeDiagnostic.Format"/> names the engine behind a finding and is null for the workflow's own; the stage is recorded in the details.</summary>
internal static class WorkflowDiagnostics {
    private const string Stage = WorkflowDiagnosticJsonConverter.Stage;

    internal static OfficeDiagnostic Create(string code, string message, OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Information,
        string? stage = null, IReadOnlyDictionary<string, string>? details = null, string? format = null, string? location = null,
        OfficeConversionLossKind lossKind = OfficeConversionLossKind.None) {
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        if (details != null) foreach (KeyValuePair<string, string> detail in details) values[detail.Key] = detail.Value;
        if (stage != null) {
            // A converter may report a fact of the same name; both are kept.
            if (values.TryGetValue(Stage, out string? fact) && fact != stage) values[WorkflowDiagnosticJsonConverter.ReportedStage] = fact;
            values[Stage] = stage;
        }
        return new OfficeDiagnostic(code, severity, message, location, format, lossKind, values);
    }

    /// <summary>Records an engine's finding at a workflow stage.</summary>
    internal static OfficeDiagnostic From(OfficeDiagnostic finding, OfficeDiagnosticSeverity severity, string stage, IReadOnlyDictionary<string, string>? details = null) =>
        Create(finding.Code, finding.Message, severity, stage, details ?? finding.Details, finding.Format ?? string.Empty, finding.Location, finding.LossKind);
}
