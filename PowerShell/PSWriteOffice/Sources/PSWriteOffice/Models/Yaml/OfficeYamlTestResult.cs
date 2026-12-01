using OfficeIMO.Json;
using OfficeIMO.Yaml;

namespace PSWriteOffice.Models.Yaml;

/// <summary>The outcome of Test-OfficeYaml -Detailed for one input.</summary>
public sealed class OfficeYamlTestResult {
    internal OfficeYamlTestResult(string? path, IReadOnlyList<OfficeDiagnostic> diagnostics, YamlException? error = null, IReadOnlyList<JsonSchemaValidationResult>? schemaValidation = null) {
        Path = path;
        SchemaValidation = OfficeConfigurationSchemaResult.FromResults(schemaValidation);
        Diagnostics = diagnostics;
        if (error != null) {
            OfficeDiagnostic failure = error.ToDiagnostic();
            Code = failure.Code;
            Message = failure.Message;
            Line = error.Line;
            Column = error.Column;
            Diagnostics = diagnostics.Append(failure).ToArray();
        } else if (SchemaValidation.SelectMany(document => document.Findings).FirstOrDefault() is { } finding) {
            Code = "json-schema-validation-failed";
            Message = finding.Message;
            Line = finding.Line;
            Column = finding.Column;
        }
    }

    /// <summary>The file tested, or null for text.</summary>
    public string? Path { get; }
    /// <summary>Whether the input loaded and passed any requested JSON Schema checks.</summary>
    public bool IsValid => Code == null;
    /// <summary>The diagnostic code of the error, such as yaml-syntax-unexpected-token, or null when valid.</summary>
    public string? Code { get; }
    /// <summary>The error message with the offending source line, or null when valid.</summary>
    public string? Message { get; }
    /// <summary>The 1-based line of the error, or 0 when valid or unknown.</summary>
    public int Line { get; }
    /// <summary>The 1-based column of the error, or 0 when valid or unknown.</summary>
    public int Column { get; }
    /// <summary>JSON Schema results in document order, or an empty list when no schema was evaluated.</summary>
    public IReadOnlyList<OfficeConfigurationSchemaResult> SchemaValidation { get; }
    /// <summary>
    /// Warnings and notes the engine recorded while loading, such as accepted lenient indentation or duplicate keys,
    /// followed by the error when the input does not load.
    /// </summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }
}
