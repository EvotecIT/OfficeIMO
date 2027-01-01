using System.Collections.ObjectModel;

namespace OfficeIMO.Reporting;

/// <summary>A declaration or reference found in one report or embedded report.</summary>
public sealed class ReportReference {
    internal ReportReference(string scope, string kind, string name) => (Scope, Kind, Name) = (scope, kind, name);

    /// <summary>Gets the root or embedded definition path.</summary>
    public string Scope { get; }

    /// <summary>Gets Table, Field, Formula or Parameter.</summary>
    public string Kind { get; }

    /// <summary>Gets the untrusted name from the report. A table name identifies a report alias.</summary>
    public string Name { get; }
}

/// <summary>Names matching the requested search and unresolved operations for one report file.</summary>
public sealed class ReportSearchResult {
    internal ReportSearchResult(ReportInventoryEntry entry) {
        RelativePath = entry.RelativePath;
        References = entry.References;
        var blockers = new Dictionary<string, IReadOnlyList<string>>(StringComparer.Ordinal);
        if (entry.DefinitionGaps.Count != 0) blockers.Add("Definition", entry.DefinitionGaps);
        if (entry.IncompleteSearch) blockers.Add("Search", new ReportReadOnlyList<string>(["CRYSTAL_SEARCH_EXPRESSION_UNSUPPORTED"]));
        if (entry.Finding is { } problem) blockers.Add("Load", new ReportReadOnlyList<string>([problem.Code]));
        else {
            foreach (var readiness in entry.Readiness) {
                if (readiness.Value.Status != ReportInventoryStatus.Supported)
                    blockers.Add(readiness.Key.ToString(), new ReportReadOnlyList<string>([readiness.Value.Code]));
            }
        }
        if (entry.SavedDataFinding is { } saved) blockers.Add("SavedData", new ReportReadOnlyList<string>([saved.Code]));
        Blockers = new ReadOnlyDictionary<string, IReadOnlyList<string>>(blockers);
    }

    /// <summary>Gets the file path relative to the selected directory.</summary>
    public string RelativePath { get; }

    /// <summary>Gets the matching names. A definition or load blocker can leave this list incomplete.</summary>
    public IReadOnlyList<ReportReference> References { get; }

    /// <summary>Gets diagnostic codes by operation, including output approximations. A clear check still requires data at run time.</summary>
    public IReadOnlyDictionary<string, IReadOnlyList<string>> Blockers { get; }
}
