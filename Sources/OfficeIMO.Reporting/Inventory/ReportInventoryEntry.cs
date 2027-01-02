using System.Collections.ObjectModel;

namespace OfficeIMO.Reporting;

/// <summary>What an inventory established about one output of a report.</summary>
public enum ReportInventoryStatus {
    /// <summary>The file could not be read far enough to tell.</summary>
    Unknown,

    /// <summary>A known problem prevents this output.</summary>
    Blocked,

    /// <summary>The report can be saved as this output with differences that the export reports.</summary>
    Approximate,

    /// <summary>The report uses only features this output supports. Data problems, or items that don't fit the page, can still stop an export.</summary>
    Supported
}

/// <summary>A redacted inspection diagnostic with a stable code.</summary>
public sealed record ReportInventoryFinding {
    internal ReportInventoryFinding(string code, ReportInventoryStatus status) {
        Code = code;
        Status = status;
    }

    /// <summary>Gets the format, traversal or output diagnostic code.</summary>
    public string Code { get; }

    /// <summary>Gets the resulting readiness status.</summary>
    public ReportInventoryStatus Status { get; }
}

/// <summary>A parameter declaration found by an inventory.</summary>
public sealed record ReportInventoryParameter {
    internal ReportInventoryParameter(string name, Type? valueType) {
        Name = name;
        ValueType = valueType;
    }

    /// <summary>Gets the declared parameter name.</summary>
    public string Name { get; }

    /// <summary>Gets the normalized CLR scalar type when the declaration is recognized.</summary>
    public Type? ValueType { get; }
}

/// <summary>One report file in an inventory.</summary>
public sealed class ReportInventoryEntry {
    private static readonly IReadOnlyDictionary<string, int> NoFeatures =
        new ReadOnlyDictionary<string, int>(new Dictionary<string, int>());

    internal ReportInventoryEntry(string relativePath, string format, string? sourceSha256, ReportInventoryInspection inspection) {
        RelativePath = relativePath;
        References = inspection.References;
        DefinitionGaps = inspection.DefinitionGaps;
        SearchGaps = inspection.SearchGaps;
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
            .Select(parameter => new ReportInventoryParameter(parameter.Name, parameter.ValueType)).ToArray();
        Parameters = parameters is null ? Array.Empty<ReportInventoryParameter>() : Array.AsReadOnly(parameters.ToArray());
        DeclaredSavedRows = inspection.DeclaredSavedRows;
        HasExternalDataBinding = inspection.HasExternalDataBinding ?? inspection.Definition?.SourceMetadata?.HasExternalDataBinding;
        IsEncrypted = inspection.IsEncrypted;
        Finding = inspection.Finding;
        SavedDataFinding = inspection.SavedDataFinding;
        Readiness = new ReadOnlyDictionary<ReportOutputs, ReportInventoryFinding>(
            ReportDocument.AllOutputs.ToDictionary(output => output, output => InspectOutput(inspection, output)));
    }

    /// <summary>Gets the path relative to the scanned folder.</summary>
    public string RelativePath { get; }

    internal IReadOnlyList<ReportReference> References { get; }
    internal IReadOnlyList<string> DefinitionGaps { get; }
    internal IReadOnlyList<string> SearchGaps { get; }

    /// <summary>Gets the registered input format for the file, or <c>Folder</c> for a subfolder that could not be read.</summary>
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
    public IReadOnlyList<ReportInventoryParameter> Parameters { get; }

    /// <summary>Gets the saved record count declared by the source catalog, when available.</summary>
    public int? DeclaredSavedRows { get; }

    /// <summary>Gets whether the report content is encrypted, for formats that support it.</summary>
    public bool? IsEncrypted { get; }

    /// <summary>Gets whether inspection identified an external data binding, when known.</summary>
    public bool? HasExternalDataBinding { get; }

    /// <summary>Gets the diagnostic for a failure or unknown definition profile, if any.</summary>
    public ReportInventoryFinding? Finding { get; }

    /// <summary>Gets the diagnostic for a known saved data blocker, if any.</summary>
    public ReportInventoryFinding? SavedDataFinding { get; }

    /// <summary>Gets what is known about each output.</summary>
    public IReadOnlyDictionary<ReportOutputs, ReportInventoryFinding> Readiness { get; }

    private static ReportInventoryFinding InspectOutput(ReportInventoryInspection inspection, ReportOutputs output) {
        if (inspection.Definition is not { } definition) {
            return inspection.Finding ?? new ReportInventoryFinding("REPORT_INVENTORY_DEFINITION_UNKNOWN", ReportInventoryStatus.Unknown);
        }
        try {
            var losses = definition.Compile(output, OfficeLossPolicy.Report).Diagnostics;
            return losses.Count == 0 ? new ReportInventoryFinding("REPORT_DEFINITION_SUPPORTED", ReportInventoryStatus.Supported)
                : new ReportInventoryFinding(losses[0].Code, ReportInventoryStatus.Approximate);
        } catch (ReportException exception) {
            return new ReportInventoryFinding(exception.Code, ReportInventoryStatus.Blocked);
        }
    }
}
