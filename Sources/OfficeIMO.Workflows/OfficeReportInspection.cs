using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Workflows;

/// <summary>What a report file contains and which outputs it supports, without paths, field names, parameter values or saved rows.</summary>
public sealed record OfficeReportInspection(
    string Format, string? Profile, string? SourceSha256, string? DefinitionFingerprint, string? FingerprintMethod,
    int DatasetCount, int ParameterCount, int? DeclaredSavedRows, string? Finding, string? SavedDataFinding,
    IReadOnlyDictionary<string, int> Features, IReadOnlyDictionary<string, string> OutputCodes) {
    /// <summary>Whether the path has a report definition extension.</summary>
    public static bool Supports(string path) => Path.GetExtension(path)?.ToLowerInvariant() is ".rpt" or ".rdl" or ".rdlc";

    internal static bool IsCrystal(string path) => string.Equals(Path.GetExtension(path), ".rpt", StringComparison.OrdinalIgnoreCase);

    /// <summary>Checks which outputs a local report supports, without reading its rows or running it.</summary>
    /// <remarks>An output marked as supported still needs matching rows and parameter values.</remarks>
    public static OfficeReportInspection Inspect(string path, byte[]? crystalFormatKey = null, CancellationToken cancellationToken = default) {
        if (!Supports(path)) throw new NotSupportedException("Expected an RPT, RDL or RDLC file.");
        var format = IsCrystal(path)
            ? CrystalReport.CreateFormat(new CrystalReportLoadOptions { FormatKey = crystalFormatKey }) : RdlReport.Format;
        var entry = ReportInventory.Inspect(path, format, cancellationToken: cancellationToken);
        return new OfficeReportInspection(entry.Format, entry.Profile, entry.SourceSha256,
            entry.DefinitionFingerprint, entry.FingerprintMethod, entry.DatasetNames.Count, entry.Parameters.Count,
            entry.DeclaredSavedRows, entry.Finding?.Code, entry.SavedDataFinding?.Code, entry.Features,
            entry.Readiness.ToDictionary(pair => pair.Key.ToString(), pair => pair.Value.Code, StringComparer.Ordinal));
    }
}
