using System.Collections.ObjectModel;

namespace OfficeIMO.Reporting;

/// <summary>Lists the reports in a folder: what each one uses, which outputs it supports and what blocks the others.</summary>
/// <remarks>Reports are inspected without running them, opening data connections or reading saved rows.</remarks>
public sealed partial class ReportInventory {
    internal ReportInventory(ReportInventoryEntry[] entries) {
        Entries = Array.AsReadOnly(entries);
        FeatureTotals = new ReadOnlyDictionary<string, long>(entries.SelectMany(entry => entry.Features)
            .GroupBy(item => item.Key, StringComparer.Ordinal)
            .ToDictionary(group => group.Key, group => group.Sum(item => (long)item.Value), StringComparer.Ordinal));
        BlockerTotals = new ReadOnlyDictionary<string, int>(entries.SelectMany(entry => entry.Readiness.Values
                .Concat(entry.SavedDataFinding is { } savedProblem ? new[] { savedProblem } : Array.Empty<ReportInventoryFinding>())
                .Where(finding => finding.Status == ReportInventoryStatus.Blocked).Select(finding => finding.Code).Distinct(StringComparer.Ordinal))
            .GroupBy(code => code, StringComparer.Ordinal).ToDictionary(group => group.Key, group => group.Count(), StringComparer.Ordinal));
        ExternalDataBindingCount = entries.Count(entry => entry.HasExternalDataBinding == true);
        UnknownDataBindingCount = entries.Count(entry => entry.HasExternalDataBinding is null);
        IdenticalSources = Duplicates(entries, entry => entry.SourceSha256);
        IdenticalDefinitions = Duplicates(entries, entry => entry.DefinitionFingerprint is { } fingerprint
            ? entry.FingerprintMethod + "/" + fingerprint : null);
    }

    /// <summary>Gets the per-file results in ordinal relative-path order.</summary>
    public IReadOnlyList<ReportInventoryEntry> Entries { get; }

    /// <summary>Gets the reported feature totals across all entries.</summary>
    public IReadOnlyDictionary<string, long> FeatureTotals { get; }

    /// <summary>Gets the number of reports affected by each known blocker, counting each code once per report.</summary>
    public IReadOnlyDictionary<string, int> BlockerTotals { get; }

    /// <summary>Gets the number of reports with an identified external data binding.</summary>
    public int ExternalDataBindingCount { get; }

    /// <summary>Gets the number of reports whose data binding type could not be established.</summary>
    public int UnknownDataBindingCount { get; }

    /// <summary>Gets groups of paths with identical source bytes, keyed by source SHA-256.</summary>
    public IReadOnlyDictionary<string, IReadOnlyList<string>> IdenticalSources { get; }

    /// <summary>Gets groups of paths with identical known fingerprints, keyed by method and digest.</summary>
    public IReadOnlyDictionary<string, IReadOnlyList<string>> IdenticalDefinitions { get; }

    private static IReadOnlyDictionary<string, IReadOnlyList<string>> Duplicates(ReportInventoryEntry[] entries,
        Func<ReportInventoryEntry, string?> key) => new ReadOnlyDictionary<string, IReadOnlyList<string>>(entries
            .Select(entry => (Entry: entry, Identity: key(entry))).Where(item => item.Identity is not null)
            .GroupBy(item => item.Identity!, StringComparer.Ordinal).Where(group => group.Count() > 1)
            .ToDictionary(group => group.Key, group => (IReadOnlyList<string>)Array.AsReadOnly(group
                .Select(item => item.Entry.RelativePath).ToArray()), StringComparer.Ordinal));
}
