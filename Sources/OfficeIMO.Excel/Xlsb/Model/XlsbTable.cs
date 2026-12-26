using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.Xlsb.Model {
    /// <summary>A worksheet table decoded from a native Table part (MS-XLSB 2.1.7.51).</summary>
    internal sealed class XlsbTable {
        internal XlsbTable(string relationshipId, string partName, OfficeXmlNode definition, uint id, string displayName,
            XlsbCellRange range, uint headerRows, uint totalsRows, IReadOnlyList<string> columns, bool hasUnsupportedContent,
            IReadOnlyList<XlsbRecord>? revision, IReadOnlyList<XlsbRecord>? autoFilterRevision,
            IReadOnlyDictionary<uint, IReadOnlyList<XlsbRecord>>? columnRevisions) {
            RelationshipId = relationshipId;
            PartName = partName;
            Definition = definition;
            Id = id;
            DisplayName = displayName;
            Range = range;
            HeaderRows = headerRows;
            TotalsRows = totalsRows;
            Columns = columns;
            HasUnsupportedContent = hasUnsupportedContent;
            Revision = revision;
            AutoFilterRevision = autoFilterRevision;
            ColumnRevisions = columnRevisions;
        }

        /// <summary>The worksheet relationship id that BrtListPart names.</summary>
        internal string RelationshipId { get; }

        /// <summary>The Table part's package path without a leading slash.</summary>
        internal string PartName { get; }

        /// <summary>The canonical SpreadsheetML projection; clone it before attaching it to a document.</summary>
        internal OfficeXmlNode Definition { get; }

        internal uint Id { get; }

        internal string DisplayName { get; }

        internal XlsbCellRange Range { get; }

        internal uint HeaderRows { get; }

        internal uint TotalsRows { get; }

        /// <summary>The column captions in table order.</summary>
        internal IReadOnlyList<string> Columns { get; }

        /// <summary>The original ACUID sequence associated with the table.</summary>
        internal IReadOnlyList<XlsbRecord>? Revision { get; }
        internal IReadOnlyList<XlsbRecord>? AutoFilterRevision { get; }
        internal IReadOnlyDictionary<uint, IReadOnlyList<XlsbRecord>>? ColumnRevisions { get; }

        /// <summary>True when the part holds records the projection does not represent (XML maps, extensions).</summary>
        internal bool HasUnsupportedContent { get; set; }

        /// <summary>Whether a column formula or totals formula stays in the native part because it could not be read.</summary>
        internal bool HasUnreadFormula { get; set; }

        /// <summary>
        /// False when the worksheet keeps its tables native because another of its table parts is unreadable. Formulas that
        /// name such a table are not decoded either, so no projected name or cell refers to a table missing from the model.
        /// </summary>
        internal bool IsProjected { get; set; } = true;
    }
}
