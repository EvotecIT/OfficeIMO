namespace OfficeIMO.Excel.Xlsb.Model {
    /// <summary>A pivot cache, decoded from a PivotCache Definition part and its records. The native parts are among the workbook's related parts.</summary>
    internal sealed class XlsbPivotCache {
        internal XlsbPivotCache(uint id, string partName, byte[] definition) {
            Id = id;
            PartName = partName;
            Definition = definition;
        }

        /// <summary>The number by which pivot tables name the cache.</summary>
        internal uint Id { get; }

        /// <summary>The PivotCache Definition part, without a leading slash.</summary>
        internal string PartName { get; }

        /// <summary>The definition as a SpreadsheetML part.</summary>
        internal byte[] Definition { get; }

        internal string? RecordsPartName { get; set; }

        /// <summary>The definition's relationship to its records.</summary>
        internal string? RecordsRelationshipId { get; set; }

        /// <summary>The records as a SpreadsheetML part, or null when the cache was stored without them.</summary>
        internal byte[]? Records { get; set; }
    }

    /// <summary>A pivot table, decoded from a PivotTable part.</summary>
    internal sealed class XlsbPivotTable {
        internal XlsbPivotTable(string relationshipId, string partName, string name, byte[] definition, XlsbPivotCache cache, string cacheRelationshipId) {
            RelationshipId = relationshipId;
            PartName = partName;
            Name = name;
            Definition = definition;
            Cache = cache;
            CacheRelationshipId = cacheRelationshipId;
        }

        /// <summary>The worksheet relationship that names the part.</summary>
        internal string RelationshipId { get; }

        internal string PartName { get; }

        internal string Name { get; }

        /// <summary>The pivot table as a SpreadsheetML part.</summary>
        internal byte[] Definition { get; }

        internal XlsbPivotCache Cache { get; }

        /// <summary>The pivot table's relationship to its cache.</summary>
        internal string CacheRelationshipId { get; }
    }
}
