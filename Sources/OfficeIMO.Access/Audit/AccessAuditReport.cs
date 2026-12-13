namespace OfficeIMO.Access {
    /// <summary>What happened to an object or row between two databases.</summary>
    public enum AccessAuditChangeKind {
        /// <summary>Present only in the compared database.</summary>
        Added,
        /// <summary>Present only in the original database.</summary>
        Removed,
        /// <summary>Present in both, with different content.</summary>
        Modified
    }

    /// <summary>A deterministic, inert inventory of the decoded portions of one Access database.</summary>
    public sealed class AccessAuditSnapshot {
        internal AccessAuditSnapshot(int schemaVersion, AccessFileFormat format, AccessFormatProfile profile, AccessCatalogStatus catalogStatus,
            AccessCatalogStatus formsStatus, AccessCatalogStatus reportsStatus, AccessCatalogStatus macrosStatus, AccessCatalogStatus vbaStatus,
            string? sourceSha256, long? sourceBytes, bool isTableSelection, IReadOnlyList<AccessAuditObject> objects,
            IReadOnlyList<AccessAuditReference> references, IReadOnlyList<string> diagnosticCodes) {
            SchemaVersion = schemaVersion;
            Format = format;
            Profile = profile;
            CatalogStatus = catalogStatus;
            FormsStatus = formsStatus;
            ReportsStatus = reportsStatus;
            MacrosStatus = macrosStatus;
            VbaStatus = vbaStatus;
            SourceSha256 = sourceSha256;
            SourceBytes = sourceBytes;
            IsTableSelection = isTableSelection;
            Objects = objects;
            References = references;
            DiagnosticCodes = diagnosticCodes;
        }
        /// <summary>Version of this report layout.</summary>
        public int SchemaVersion { get; }
        /// <summary>File family of the inspected database.</summary>
        public AccessFileFormat Format { get; }
        /// <summary>Physical generation of the inspected database.</summary>
        public AccessFormatProfile Profile { get; }
        /// <summary>Whether the table and query catalog was decoded.</summary>
        public AccessCatalogStatus CatalogStatus { get; }
        /// <summary>Whether forms were decoded.</summary>
        public AccessCatalogStatus FormsStatus { get; }
        /// <summary>Whether reports were decoded.</summary>
        public AccessCatalogStatus ReportsStatus { get; }
        /// <summary>Whether macros were decoded.</summary>
        public AccessCatalogStatus MacrosStatus { get; }
        /// <summary>Whether the VBA project was decoded.</summary>
        public AccessCatalogStatus VbaStatus { get; }
        /// <summary>SHA-256 of the loaded file. Null for a new database.</summary>
        public string? SourceSha256 { get; }
        /// <summary>Size of the loaded file. Null for a new database.</summary>
        public long? SourceBytes { get; }
        /// <summary>Whether the database was loaded with only some of its tables.</summary>
        public bool IsTableSelection { get; }
        /// <summary>Tables, queries, relationships, application objects, modules and resources.</summary>
        public IReadOnlyList<AccessAuditObject> Objects { get; }
        /// <summary>Dependencies observed between those objects.</summary>
        public IReadOnlyList<AccessAuditReference> References { get; }
        /// <summary>Distinct codes of the findings raised while decoding.</summary>
        public IReadOnlyList<string> DiagnosticCodes { get; }
    }

    /// <summary>A named catalog item with the available typed properties and opaque fingerprints.</summary>
    public sealed class AccessAuditObject {
        internal AccessAuditObject(string kind, string name, string availability, IReadOnlyList<AccessAuditProperty> properties) {
            Kind = kind;
            Name = name;
            Availability = availability;
            Properties = properties;
        }
        /// <summary>Object kind, such as table, query, form or vba-module.</summary>
        public string Kind { get; }
        /// <summary>Object name.</summary>
        public string Name { get; }
        /// <summary>How much was read: decoded, encoded, linked, opaque or the catalog status.</summary>
        public string Availability { get; }
        /// <summary>Typed values and fingerprints in a stable order.</summary>
        public IReadOnlyList<AccessAuditProperty> Properties { get; }
    }

    /// <summary>A typed property or an explicitly named fingerprint of stored content.</summary>
    public sealed class AccessAuditProperty {
        internal AccessAuditProperty(string name, string? value) {
            Name = name;
            Value = value;
        }
        /// <summary>Property path.</summary>
        public string Name { get; }
        /// <summary>Invariant text of the value, or a SHA-256 fingerprint.</summary>
        public string? Value { get; }
    }

    /// <summary>An observed dependency, with no executable expression, connection string, or external path.</summary>
    public sealed class AccessAuditReference {
        internal AccessAuditReference(string sourceKind, string sourceName, string kind, string status, string? targetKind, string? targetName,
            string? targetTable, string? sourceMember = null, string? unresolvedSha256 = null) {
            SourceKind = sourceKind;
            SourceName = sourceName;
            Kind = kind;
            Status = status;
            TargetKind = targetKind;
            TargetName = targetName;
            TargetTable = targetTable;
            SourceMember = sourceMember;
            UnresolvedSha256 = unresolvedSha256;
        }
        /// <summary>Kind of the object that holds the reference.</summary>
        public string SourceKind { get; }
        /// <summary>Name of the object that holds the reference.</summary>
        public string SourceName { get; }
        /// <summary>Reference kind, such as event-binding or query-table.</summary>
        public string Kind { get; }
        /// <summary>resolved, unresolved or external.</summary>
        public string Status { get; }
        /// <summary>Kind of the referenced object, when known.</summary>
        public string? TargetKind { get; }
        /// <summary>Name of the referenced object, when resolved.</summary>
        public string? TargetName { get; }
        /// <summary>Table that owns a referenced column.</summary>
        public string? TargetTable { get; }
        /// <summary>Property path inside the source object.</summary>
        public string? SourceMember { get; }
        /// <summary>Fingerprint of a reference that could not be resolved.</summary>
        public string? UnresolvedSha256 { get; }
    }

    /// <summary>A comparison of two databases and, when selected, one keyed table's rows.</summary>
    public sealed class AccessAuditComparison {
        internal AccessAuditComparison(int schemaVersion, AccessFormatProfile beforeProfile, AccessFormatProfile afterProfile, string? beforeSha256,
            string? afterSha256, AccessAuditCoverage beforeCoverage, AccessAuditCoverage afterCoverage,
            IReadOnlyList<AccessAuditObjectChange> objectChanges, IReadOnlyList<AccessAuditReference> addedReferences,
            IReadOnlyList<AccessAuditReference> removedReferences, string? comparedTable, IReadOnlyList<AccessAuditRowChange> rowChanges) {
            SchemaVersion = schemaVersion;
            BeforeProfile = beforeProfile;
            AfterProfile = afterProfile;
            BeforeSha256 = beforeSha256;
            AfterSha256 = afterSha256;
            BeforeCoverage = beforeCoverage;
            AfterCoverage = afterCoverage;
            ObjectChanges = objectChanges;
            AddedReferences = addedReferences;
            RemovedReferences = removedReferences;
            ComparedTable = comparedTable;
            RowChanges = rowChanges;
        }
        /// <summary>Version of this report layout.</summary>
        public int SchemaVersion { get; }
        /// <summary>Physical generation of the original database.</summary>
        public AccessFormatProfile BeforeProfile { get; }
        /// <summary>Physical generation of the compared database.</summary>
        public AccessFormatProfile AfterProfile { get; }
        /// <summary>SHA-256 of the original file.</summary>
        public string? BeforeSha256 { get; }
        /// <summary>SHA-256 of the compared file.</summary>
        public string? AfterSha256 { get; }
        /// <summary>What was decoded in the original database.</summary>
        public AccessAuditCoverage BeforeCoverage { get; }
        /// <summary>What was decoded in the compared database.</summary>
        public AccessAuditCoverage AfterCoverage { get; }
        /// <summary>Added, removed and modified objects.</summary>
        public IReadOnlyList<AccessAuditObjectChange> ObjectChanges { get; }
        /// <summary>References found only in the compared database.</summary>
        public IReadOnlyList<AccessAuditReference> AddedReferences { get; }
        /// <summary>References found only in the original database.</summary>
        public IReadOnlyList<AccessAuditReference> RemovedReferences { get; }
        /// <summary>Table whose rows were compared. Null when only the design was compared.</summary>
        public string? ComparedTable { get; }
        /// <summary>Changed rows of the compared table.</summary>
        public IReadOnlyList<AccessAuditRowChange> RowChanges { get; }
    }

    /// <summary>Inventory availability and known limitations on one side of a comparison.</summary>
    public sealed class AccessAuditCoverage {
        internal AccessAuditCoverage(AccessCatalogStatus catalogStatus, AccessCatalogStatus formsStatus, AccessCatalogStatus reportsStatus,
            AccessCatalogStatus macrosStatus, AccessCatalogStatus vbaStatus, IReadOnlyList<string> diagnosticCodes) {
            CatalogStatus = catalogStatus;
            FormsStatus = formsStatus;
            ReportsStatus = reportsStatus;
            MacrosStatus = macrosStatus;
            VbaStatus = vbaStatus;
            DiagnosticCodes = diagnosticCodes;
        }
        /// <summary>Whether the table and query catalog was decoded.</summary>
        public AccessCatalogStatus CatalogStatus { get; }
        /// <summary>Whether forms were decoded.</summary>
        public AccessCatalogStatus FormsStatus { get; }
        /// <summary>Whether reports were decoded.</summary>
        public AccessCatalogStatus ReportsStatus { get; }
        /// <summary>Whether macros were decoded.</summary>
        public AccessCatalogStatus MacrosStatus { get; }
        /// <summary>Whether the VBA project was decoded.</summary>
        public AccessCatalogStatus VbaStatus { get; }
        /// <summary>Distinct codes of the findings raised while decoding.</summary>
        public IReadOnlyList<string> DiagnosticCodes { get; }
    }

    /// <summary>An added, removed or modified object and the names of its changed properties.</summary>
    public sealed class AccessAuditObjectChange {
        internal AccessAuditObjectChange(string kind, string name, AccessAuditChangeKind change, IReadOnlyList<string> properties) {
            Kind = kind;
            Name = name;
            Change = change;
            Properties = properties;
        }
        /// <summary>Object kind.</summary>
        public string Kind { get; }
        /// <summary>Object name.</summary>
        public string Name { get; }
        /// <summary>What happened to the object.</summary>
        public AccessAuditChangeKind Change { get; }
        /// <summary>Changed property paths of a modified object.</summary>
        public IReadOnlyList<string> Properties { get; }
    }

    /// <summary>A changed row identified by its primary key. No other row values are returned.</summary>
    public sealed class AccessAuditRowChange {
        internal AccessAuditRowChange(string key, AccessAuditChangeKind change) {
            Key = key;
            Change = change;
        }
        /// <summary>Invariant text of the primary key.</summary>
        public string Key { get; }
        /// <summary>What happened to the row.</summary>
        public AccessAuditChangeKind Change { get; }
    }

    /// <summary>Compares references by their complete content.</summary>
    internal sealed class AccessAuditReferenceComparer : IEqualityComparer<AccessAuditReference> {
        internal static readonly AccessAuditReferenceComparer Instance = new AccessAuditReferenceComparer();
        private static (string, string, string, string, string?, string?, string?, (string?, string?)) Key(AccessAuditReference item) =>
            (item.SourceKind, item.SourceName, item.Kind, item.Status, item.TargetKind, item.TargetName, item.TargetTable,
                (item.SourceMember, item.UnresolvedSha256));
        public bool Equals(AccessAuditReference? x, AccessAuditReference? y) => x == null || y == null ? x == y : Key(x).Equals(Key(y));
        public int GetHashCode(AccessAuditReference item) => Key(item).GetHashCode();
    }

    /// <summary>Selects row comparison and its limit for <see cref="AccessDocument.CompareTo"/>.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class AccessCompareOptions {
        /// <summary>Table whose rows are compared by primary key. Null compares only the design.</summary>
        public string? TableName { get; set; }
        /// <summary>Maximum rows read from each side of the selected table.</summary>
        public long MaxRows { get; set; } = 1_000_000;
        internal void Validate() {
            if (TableName != null) AccessNamedObject.ValidateName(TableName);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRows);
        }
    }
}
