using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Workflows;

/// <summary>Definition readiness without paths, field names, parameter values or embedded records.</summary>
public sealed record OfficeReportInspection(
    string Format, string? Profile, string? SourceSha256, string? DefinitionFingerprint, string? FingerprintMethod,
    int DatasetCount, int ParameterCount, int? DeclaredSavedRows, string? Finding, string? SavedDataFinding,
    IReadOnlyDictionary<string, int> Features, IReadOnlyDictionary<string, string> OutputCodes) {
    /// <summary>Whether the path has a report definition extension.</summary>
    public static bool Supports(string path) => Path.GetExtension(path)?.ToLowerInvariant() is ".rpt" or ".rdl" or ".rdlc";

    /// <summary>Checks an inert local definition. A compiled output still requires valid bindings and a successful run.</summary>
    public static OfficeReportInspection Inspect(string path, CancellationToken cancellationToken = default) {
        if (!Supports(path)) throw new NotSupportedException("Expected an RPT, RDL or RDLC file.");
        var format = string.Equals(Path.GetExtension(path), ".rpt", StringComparison.OrdinalIgnoreCase)
            ? CrystalReportImport.EstateFormat : RdlReport.EstateFormat;
        var entry = ReportEstate.Inspect(path, format, cancellationToken: cancellationToken);
        return new OfficeReportInspection(entry.Format, entry.Profile, entry.SourceSha256,
            entry.DefinitionFingerprint, entry.FingerprintMethod, entry.DatasetNames.Count, entry.Parameters.Count,
            entry.DeclaredSavedRows, entry.Finding?.Code, entry.SavedDataFinding?.Code, entry.Features,
            entry.Readiness.ToDictionary(pair => pair.Key.ToString(), pair => pair.Value.Code, StringComparer.Ordinal));
    }
}
