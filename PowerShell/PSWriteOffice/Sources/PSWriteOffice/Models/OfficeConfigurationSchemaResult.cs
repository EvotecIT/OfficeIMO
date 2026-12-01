using OfficeIMO.Json;

namespace PSWriteOffice.Models;

/// <summary>The JSON Schema verdict for one YAML stream part or TOML document.</summary>
public sealed class OfficeConfigurationSchemaResult {
    private OfficeConfigurationSchemaResult(JsonSchemaValidationResult result, int documentNumber) {
        DocumentNumber = documentNumber;
        IsValid = result.IsValid;
        IsTruncated = result.IsTruncated;
        UncheckedFormats = result.UncheckedFormats;
        Findings = result.Findings.Select(finding => new OfficeConfigurationSchemaFinding(finding)).ToArray();
    }

    /// <summary>The one-based document number in the input.</summary>
    public int DocumentNumber { get; }
    /// <summary>Whether the document passed validation.</summary>
    public bool IsValid { get; }
    /// <summary>Whether validation stopped at the error limit.</summary>
    public bool IsTruncated { get; }
    /// <summary>Format annotations that were not checked.</summary>
    public IReadOnlyList<string> UncheckedFormats { get; }
    /// <summary>Positioned findings detached from the underlying document.</summary>
    public IReadOnlyList<OfficeConfigurationSchemaFinding> Findings { get; }

    internal static IReadOnlyList<OfficeConfigurationSchemaResult> FromResults(IReadOnlyList<JsonSchemaValidationResult>? results) =>
        results == null
            ? Array.Empty<OfficeConfigurationSchemaResult>()
            : results.Select((result, index) => new OfficeConfigurationSchemaResult(result, index + 1)).ToArray();
}

/// <summary>A positioned JSON Schema finding available after the input document is closed.</summary>
public sealed class OfficeConfigurationSchemaFinding {
    internal OfficeConfigurationSchemaFinding(JsonSchemaFinding finding) {
        InstancePath = finding.InstancePath;
        SchemaPath = finding.SchemaPath;
        Keyword = finding.Keyword;
        Message = finding.Message;
        Line = finding.Line;
        Column = finding.Column;
    }

    /// <summary>The JSON Pointer of the reported instance value.</summary>
    public string InstancePath { get; }
    /// <summary>The JSON Pointer of the failing schema keyword.</summary>
    public string SchemaPath { get; }
    /// <summary>The keyword that failed, or the name of the validation check.</summary>
    public string Keyword { get; }
    /// <summary>The validation message.</summary>
    public string Message { get; }
    /// <summary>The one-based source line, or zero when unknown.</summary>
    public int Line { get; }
    /// <summary>The one-based source column, or zero when unknown.</summary>
    public int Column { get; }
}
