namespace OfficeIMO.Pdf;

/// <summary>Explicit, reproducible recoveries applied by lenient PDF parsing.</summary>
public sealed class PdfRepairReport {
    internal PdfRepairReport(IReadOnlyList<PdfRepairDiagnostic> diagnostics, int sourceObjectHeaders) {
        Diagnostics = diagnostics;
        SourceObjectHeaders = sourceObjectHeaders;
    }

    /// <summary>Structural recoveries in deterministic source order.</summary>
    public IReadOnlyList<PdfRepairDiagnostic> Diagnostics { get; }

    /// <summary>The indirect-object headers found in the source, including those of replaced objects.</summary>
    internal int SourceObjectHeaders { get; }

    /// <summary>True when lenient parsing recovered at least one defect.</summary>
    public bool HasRepairs => Diagnostics.Count > 0;

    /// <summary>Number of deterministic structural recoveries.</summary>
    public int RepairCount => Diagnostics.Count(static diagnostic => diagnostic.WasRecovered);

    /// <summary>Number of detected issues intentionally left unchanged.</summary>
    public int DetectionOnlyCount => Diagnostics.Count(static diagnostic => !diagnostic.WasRecovered);

    // An index rebuilt from complete objects can still support precise feature detection.
    // Lost objects or uncertain object/stream boundaries require conservative marker checks.
    internal bool HasIncompleteObjectCoverage => Diagnostics.Any(static diagnostic => diagnostic.Code is
        "unreadable-indirect-object" or "missing-end-object" or "incorrect-stream-length" or
        "missing-stream-length" or "duplicate-object-identifier");

    // A missing cross-reference or an unresolved name does not mean that pages were lost; these defects do.
    internal bool HasLostPages => Diagnostics.Any(static diagnostic => diagnostic.Code is
        "broken-page-tree-root" or "missing-page-tree-kids" or "invalid-page-tree-kid" or "incorrect-page-tree-count" or
        "unreadable-indirect-object" or "missing-end-object");

    /// <summary>
    /// Page-tree entries whose page, or branch of pages, is not in the file. A root without /Kids counts as one when
    /// fewer pages were found than it declares. A wrong /Count alone does not mean that pages were lost.
    /// </summary>
    internal int MissingPageTreeEntries => Diagnostics.Count(static diagnostic =>
        diagnostic.Code == "invalid-page-tree-kid" || diagnostic.Code == "missing-page-tree-kids" && !diagnostic.WasRecovered);

    internal bool HasUnreadableObjects => Diagnostics.Any(static diagnostic => diagnostic.Code == "unreadable-indirect-object");

    internal PdfRepairReport Append(IEnumerable<PdfRepairDiagnostic> diagnostics) {
        PdfRepairDiagnostic[] appended = diagnostics.ToArray();
        if (appended.Length == 0) return this;
        return new PdfRepairReport(Diagnostics.Concat(appended).ToArray(), SourceObjectHeaders);
    }
}
