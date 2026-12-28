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
    /// <param name="path">The RPT, RDL or RDLC file.</param>
    /// <param name="crystalFormatKey">The 16-byte key for encrypted Crystal reports. OfficeIMO does not include it.</param>
    /// <param name="useUntrustedLimits">Whether to apply the lower size limits meant for files from outside sources.</param>
    /// <param name="cancellationToken">Cancels the inspection.</param>
    /// <remarks>An output marked as supported still needs matching rows and parameter values.</remarks>
    public static OfficeReportInspection Inspect(string path, byte[]? crystalFormatKey = null, bool useUntrustedLimits = false,
        CancellationToken cancellationToken = default) => Inspect(path, File.OpenRead, crystalFormatKey, useUntrustedLimits, cancellationToken);

    internal static OfficeReportInspection Inspect(string path, Func<string, FileStream> open, byte[]? crystalFormatKey, bool useUntrustedLimits,
        CancellationToken cancellationToken) {
        if (!Supports(path)) throw new NotSupportedException("Expected an RPT, RDL or RDLC file.");
        ReportFormat format;
        if (IsCrystal(path)) {
            var load = useUntrustedLimits ? CrystalReportLoadOptions.UntrustedDefaults : new CrystalReportLoadOptions();
            load.FormatKey = crystalFormatKey;
            format = CrystalReport.CreateFormat(load);
        } else {
            format = useUntrustedLimits ? RdlReport.CreateFormat(RdlReportLoadOptions.UntrustedDefaults) : RdlReport.Format;
        }
        cancellationToken.ThrowIfCancellationRequested();
        using FileStream source = open(path);
        var entry = ReportInventory.Inspect(source, format, cancellationToken: cancellationToken);
        return new OfficeReportInspection(entry.Format, entry.Profile, entry.SourceSha256,
            entry.DefinitionFingerprint, entry.FingerprintMethod, entry.DatasetNames.Count, entry.Parameters.Count,
            entry.DeclaredSavedRows, entry.Finding?.Code, entry.SavedDataFinding?.Code, entry.Features,
            entry.Readiness.ToDictionary(pair => pair.Key.ToString(), pair => pair.Value.Code, StringComparer.Ordinal));
    }
}
