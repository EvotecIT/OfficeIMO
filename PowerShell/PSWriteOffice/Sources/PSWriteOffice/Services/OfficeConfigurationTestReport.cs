using System.Globalization;
using OfficeIMO.Json;

namespace PSWriteOffice.Services;

/// <summary>Builds the validation report Test-OfficeToml and Test-OfficeYaml return for one input.</summary>
internal static class OfficeConfigurationTestReport {
    internal const string SchemaFailureCode = "json-schema-validation-failed";

    /// <summary>Combines load diagnostics, a load failure and JSON Schema results into one report.</summary>
    /// <param name="path">The file tested, or null for text; recorded as the Path detail of every finding.</param>
    /// <param name="format">The format name recorded on the findings.</param>
    /// <param name="diagnostics">Warnings the load reported.</param>
    /// <param name="failure">The error that stopped the load, or null.</param>
    /// <param name="position">Where the load failure is.</param>
    /// <param name="schemaResults">JSON Schema results in document order; they become the report's native reports.</param>
    internal static OfficeValidationReport Create(string? path, string format, IEnumerable<OfficeDiagnostic> diagnostics,
        OfficeDiagnostic? failure = null, OfficeTextPosition position = default, IReadOnlyList<JsonSchemaValidationResult>? schemaResults = null) {
        var findings = new List<OfficeDiagnostic>();
        foreach (OfficeDiagnostic diagnostic in diagnostics) findings.Add(WithSource(diagnostic, path, default));
        if (failure != null) findings.Add(WithSource(failure, path, position));
        if (schemaResults != null) {
            for (int index = 0; index < schemaResults.Count; index++) {
                foreach (JsonSchemaFinding finding in schemaResults[index].Findings) {
                    var details = Details(path, finding.Line, finding.Column);
                    details["Document"] = (index + 1).ToString(CultureInfo.InvariantCulture);
                    details["InstancePath"] = finding.InstancePath;
                    details["SchemaPath"] = finding.SchemaPath;
                    details["Keyword"] = finding.Keyword;
                    findings.Add(new OfficeDiagnostic(SchemaFailureCode, OfficeDiagnosticSeverity.Error, finding.Message,
                        finding.Line > 0 ? new OfficeTextPosition(0, finding.Line, finding.Column).ToString() : null, format, details: details));
                }
            }
        }
        return new OfficeValidationReport(findings, schemaResults?.Cast<object>());
    }

    private static OfficeDiagnostic WithSource(OfficeDiagnostic diagnostic, string? path, OfficeTextPosition position) {
        var details = diagnostic.Details.ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal);
        foreach (var pair in Details(path, position.Line, position.Column)) details[pair.Key] = pair.Value;
        return new OfficeDiagnostic(diagnostic.Code, diagnostic.Severity, diagnostic.Message, diagnostic.Location,
            diagnostic.Format, diagnostic.LossKind, details);
    }

    private static Dictionary<string, string> Details(string? path, int line, int column) {
        var details = new Dictionary<string, string>(StringComparer.Ordinal);
        if (path != null) details["Path"] = path;
        if (line > 0) {
            details["Line"] = line.ToString(CultureInfo.InvariantCulture);
            details["Column"] = column.ToString(CultureInfo.InvariantCulture);
        }
        return details;
    }
}
