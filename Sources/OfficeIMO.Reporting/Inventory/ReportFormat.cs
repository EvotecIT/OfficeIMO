namespace OfficeIMO.Reporting;

/// <summary>A report format that a <see cref="ReportInventory"/> can read, such as <c>RdlReport.Format</c> or <c>CrystalReport.Format</c>.</summary>
public sealed class ReportFormat {
    private readonly string[] _suffixes;
    private readonly Func<Stream, CancellationToken, ReportInventoryInspection> _inspect;

    internal ReportFormat(string name, string[] suffixes, Func<Stream, CancellationToken, ReportInventoryInspection> inspect) {
        Name = name;
        _suffixes = suffixes;
        _inspect = inspect;
    }

    /// <summary>Gets the format name used in inventory results.</summary>
    public string Name { get; }

    internal IReadOnlyList<string> Suffixes => _suffixes;

    internal ReportInventoryInspection Inspect(Stream source, CancellationToken token) => _inspect(source, token);
}

internal sealed record ReportInventoryInspection(
    string? Profile = null,
    string? Fingerprint = null,
    string? FingerprintMethod = null,
    ReportDocument? Definition = null,
    IReadOnlyDictionary<string, int>? Features = null,
    int? DeclaredSavedRows = null,
    bool? HasExternalDataBinding = null,
    ReportInventoryFinding? Finding = null,
    IReadOnlyList<string>? DeclaredDatasets = null,
    IReadOnlyList<ReportInventoryParameter>? DeclaredParameters = null,
    ReportInventoryFinding? SavedDataFinding = null,
    bool? IsEncrypted = null) {
    internal IReadOnlyList<ReportReference> References { get; init; } = [];
    internal IReadOnlyList<string> DefinitionGaps { get; init; } = [];
    internal IReadOnlyList<string> SearchGaps { get; init; } = [];
}
