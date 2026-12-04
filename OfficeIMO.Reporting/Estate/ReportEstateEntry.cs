using System.Collections.ObjectModel;

namespace OfficeIMO.Reporting;

/// <summary>Indicates what an inert inspection established about one output.</summary>
public enum ReportEstateStatus {
    /// <summary>The available inspection did not establish the output's definition readiness.</summary>
    Unknown,

    /// <summary>A known input, format or compile failure prevents compiling this output.</summary>
    Blocked,

    /// <summary>The definition compiled for the output. Data binding, rendering and producer acceptance remain separate.</summary>
    DefinitionCompiled
}

/// <summary>A redacted inspection diagnostic with a stable code.</summary>
public sealed record ReportEstateFinding {
    internal ReportEstateFinding(string code, ReportEstateStatus status) {
        Code = code;
        Status = status;
    }

    /// <summary>Gets the format, traversal or output diagnostic code.</summary>
    public string Code { get; }

    /// <summary>Gets the resulting readiness status.</summary>
    public ReportEstateStatus Status { get; }
}

/// <summary>A parameter declaration found by the estate inspector.</summary>
public sealed record ReportEstateParameter {
    internal ReportEstateParameter(string name, Type? valueType) {
        Name = name;
        ValueType = valueType;
    }

    /// <summary>Gets the declared parameter name.</summary>
    public string Name { get; }

    /// <summary>Gets the normalized CLR scalar type when the declaration is recognized.</summary>
    public Type? ValueType { get; }
}

/// <summary>The source identity, format facts and compile readiness of one report in an estate.</summary>
public sealed class ReportEstateEntry {
    private static readonly IReadOnlyDictionary<string, int> NoFeatures =
        new ReadOnlyDictionary<string, int>(new Dictionary<string, int>());
    private static readonly ReportOutputs[] Outputs = (ReportOutputs[])Enum.GetValues(typeof(ReportOutputs));

    internal ReportEstateEntry(string relativePath, string format, string? sourceSha256, ReportEstateInspection inspection) {
        RelativePath = relativePath;
        Format = format;
        SourceSha256 = sourceSha256;
        Profile = inspection.Profile ?? inspection.Definition?.Profile;
        DefinitionFingerprint = inspection.Fingerprint;
        FingerprintMethod = inspection.FingerprintMethod;
        Features = inspection.Features is { } features
            ? new ReadOnlyDictionary<string, int>(features.ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal))
            : NoFeatures;
        DatasetNames = inspection.DeclaredDatasets is { } datasets ? Array.AsReadOnly(datasets.ToArray())
            : inspection.Definition?.DatasetNames ?? Array.Empty<string>();
        var parameters = inspection.DeclaredParameters ?? inspection.Definition?.Parameters
            .Select(parameter => new ReportEstateParameter(parameter.Name, parameter.ValueType)).ToArray();
        Parameters = parameters is null ? Array.Empty<ReportEstateParameter>() : Array.AsReadOnly(parameters.ToArray());
        DeclaredSavedRows = inspection.DeclaredSavedRows;
        HasExternalDataBinding = inspection.HasExternalDataBinding ?? inspection.Definition?.SourceMetadata?.HasExternalDataBinding;
        Finding = inspection.Finding;
        SavedDataFinding = inspection.SavedDataFinding;
        Readiness = new ReadOnlyDictionary<ReportOutputs, ReportEstateFinding>(
            Outputs.ToDictionary(output => output, output => InspectOutput(inspection, output)));
    }

    /// <summary>Gets the path relative to the scanned folder.</summary>
    public string RelativePath { get; }

    /// <summary>Gets the registered input format for the file.</summary>
    public string Format { get; }

    /// <summary>Gets the known wire or definition profile.</summary>
    public string? Profile { get; }

    /// <summary>Gets the SHA-256 digest of the bytes actually inspected, if the file could be read.</summary>
    public string? SourceSha256 { get; }

    /// <summary>Gets the definition fingerprint when the format inspector could compute one.</summary>
    public string? DefinitionFingerprint { get; }

    /// <summary>Gets the fingerprint method. Compare fingerprints only within a single method.</summary>
    public string? FingerprintMethod { get; }

    /// <summary>Gets the reported feature counts for the recognized format.</summary>
    public IReadOnlyDictionary<string, int> Features { get; }

    /// <summary>Gets the dataset names exposed by the inspected definition.</summary>
    public IReadOnlyList<string> DatasetNames { get; }

    /// <summary>Gets the parameter names and types exposed by the inspected definition.</summary>
    public IReadOnlyList<ReportEstateParameter> Parameters { get; }

    /// <summary>Gets the saved record count declared by the source catalog, when available.</summary>
    public int? DeclaredSavedRows { get; }

    /// <summary>Gets whether inspection identified an external data binding, when known.</summary>
    public bool? HasExternalDataBinding { get; }

    /// <summary>Gets the diagnostic for a failure or unknown definition profile, if any.</summary>
    public ReportEstateFinding? Finding { get; }

    /// <summary>Gets the diagnostic for a known saved data blocker, if any.</summary>
    public ReportEstateFinding? SavedDataFinding { get; }

    /// <summary>Gets the inert definition readiness for each output.</summary>
    public IReadOnlyDictionary<ReportOutputs, ReportEstateFinding> Readiness { get; }

    private static ReportEstateFinding InspectOutput(ReportEstateInspection inspection, ReportOutputs output) {
        if (inspection.Definition is not { } definition) {
            return inspection.Finding ?? new ReportEstateFinding("REPORT_ESTATE_DEFINITION_UNKNOWN", ReportEstateStatus.Unknown);
        }
        try {
            definition.Compile(output);
            return new ReportEstateFinding("REPORT_ESTATE_DEFINITION_COMPILED", ReportEstateStatus.DefinitionCompiled);
        } catch (ReportException exception) {
            return new ReportEstateFinding(exception.Code, ReportEstateStatus.Blocked);
        }
    }
}
