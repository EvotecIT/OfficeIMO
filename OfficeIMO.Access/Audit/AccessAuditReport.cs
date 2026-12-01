namespace OfficeIMO.Access {
    /// <summary>A deterministic, inert inventory of the decoded portions of one Access database.</summary>
    public sealed record AccessAuditSnapshot(
        int SchemaVersion,
        string Format,
        string Profile,
        string CatalogStatus,
        string FormsStatus,
        string ReportsStatus,
        string MacrosStatus,
        string VbaStatus,
        string? SourceSha256,
        long? SourceBytes,
        bool IsTableSelection,
        IReadOnlyList<AccessAuditObject> Objects,
        IReadOnlyList<AccessAuditReference> References,
        IReadOnlyList<string> DiagnosticCodes);

    /// <summary>A named catalog item with the available typed properties and opaque fingerprints.</summary>
    public sealed record AccessAuditObject(string Kind, string Name, string Availability, IReadOnlyList<AccessAuditProperty> Properties);

    /// <summary>A qualified property or an explicitly named fingerprint of stored content.</summary>
    public sealed record AccessAuditProperty(string Name, string? Value);

    /// <summary>An observed dependency, with no executable expression, connection string, or external path.</summary>
    public sealed record AccessAuditReference(
        string SourceKind, string SourceName, string Kind, string Status, string? TargetKind, string? TargetName, string? TargetTable,
        string? SourceMember = null, string? UnresolvedSha256 = null);

    /// <summary>A comparison of two snapshots and, when selected, one keyed table's row values.</summary>
    public sealed record AccessAuditComparison(
        int SchemaVersion,
        string BeforeProfile,
        string AfterProfile,
        string? BeforeSha256,
        string? AfterSha256,
        AccessAuditCoverage BeforeCoverage,
        AccessAuditCoverage AfterCoverage,
        IReadOnlyList<AccessAuditObjectChange> ObjectChanges,
        IReadOnlyList<AccessAuditReference> AddedReferences,
        IReadOnlyList<AccessAuditReference> RemovedReferences,
        string? ComparedTable,
        IReadOnlyList<AccessAuditRowChange> RowChanges);

    /// <summary>Inventory availability and known limitations on one side of a comparison.</summary>
    public sealed record AccessAuditCoverage(string CatalogStatus, string FormsStatus, string ReportsStatus,
        string MacrosStatus, string VbaStatus, IReadOnlyList<string> DiagnosticCodes);

    /// <summary>An added, removed, or modified item and the names of its changed properties.</summary>
    public sealed record AccessAuditObjectChange(string Kind, string Name, string Change, IReadOnlyList<string> Properties);

    /// <summary>An intentional selected-table change identified by its primary key. No other row values are returned.</summary>
    public sealed record AccessAuditRowChange(string Key, string Change);
}
