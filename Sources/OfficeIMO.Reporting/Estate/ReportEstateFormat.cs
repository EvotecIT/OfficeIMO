namespace OfficeIMO.Reporting;

/// <summary>Identifies a report format and its inert inspection implementation.</summary>
/// <remarks>
/// The set of formats is closed: instances come from the format packages, for example <c>RdlReport.EstateFormat</c>,
/// <c>RdlReport.ExchangeEstateFormat</c> and <c>CrystalReportImport.EstateFormat</c>. Applications choose which formats a scan uses.
/// </remarks>
public sealed class ReportEstateFormat {
    private readonly string[] _suffixes;
    private readonly Func<Stream, CancellationToken, ReportEstateInspection> _inspect;

    internal ReportEstateFormat(string name, string[] suffixes, Func<Stream, CancellationToken, ReportEstateInspection> inspect) {
        Name = name;
        _suffixes = suffixes;
        _inspect = inspect;
    }

    /// <summary>Gets the format name used in inventory results.</summary>
    public string Name { get; }

    internal IReadOnlyList<string> Suffixes => _suffixes;

    internal ReportEstateInspection Inspect(Stream source, CancellationToken token) => _inspect(source, token);
}

internal sealed record ReportEstateInspection(
    string? Profile = null,
    string? Fingerprint = null,
    string? FingerprintMethod = null,
    ReportDefinition? Definition = null,
    IReadOnlyDictionary<string, int>? Features = null,
    int? DeclaredSavedRows = null,
    bool? HasExternalDataBinding = null,
    ReportEstateFinding? Finding = null,
    IReadOnlyList<string>? DeclaredDatasets = null,
    IReadOnlyList<ReportEstateParameter>? DeclaredParameters = null,
    ReportEstateFinding? SavedDataFinding = null);
