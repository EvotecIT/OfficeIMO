namespace OfficeIMO.Excel.Xlsb.Model {
    /// <summary>Represents a worksheet AutoFilter and its common criteria.</summary>
    internal sealed class XlsbAutoFilter {
        private readonly List<XlsbAutoFilterColumn> _columns = new List<XlsbAutoFilterColumn>();

        internal XlsbAutoFilter(XlsbCellRange range) {
            Range = range ?? throw new ArgumentNullException(nameof(range));
        }

        internal XlsbCellRange Range { get; }

        internal IReadOnlyList<XlsbAutoFilterColumn> Columns => _columns;

        internal bool HasUnsupportedContent { get; set; }

        /// <summary>The worksheet's sort order when it sorts the filtered range, which SpreadsheetML keeps inside autoFilter.</summary>
        internal OfficeXmlNode SortState { get; set; }

        internal void AddColumn(XlsbAutoFilterColumn column) => _columns.Add(column);
    }

    /// <summary>Represents one column in a worksheet AutoFilter.</summary>
    internal sealed class XlsbAutoFilterColumn {
        private readonly List<string> _values = new List<string>();

        internal XlsbAutoFilterColumn(uint columnId) {
            ColumnId = columnId;
        }

        internal uint ColumnId { get; }

        internal bool IncludeBlank { get; set; }

        internal bool HiddenButton { get; set; }

        /// <summary>True when the column shows no button of its own, as below a merged header.</summary>
        internal bool HasNoButton { get; set; }

        /// <summary>Checked dates of an equality list: year, month, day, hour, minute, second and the grouping level.</summary>
        internal List<uint[]> DateGroups { get; } = new List<uint[]>();

        internal IReadOnlyList<string> Values => _values;

        /// <summary>True once the column has an equality-list (BrtBeginFilters) collection.</summary>
        internal bool HasValueList { get; set; }

        /// <summary>
        /// The projected SpreadsheetML criterion other than an equality list (customFilters, top10, dynamicFilter,
        /// colorFilter or iconFilter).
        /// </summary>
        internal OfficeXmlNode CriterionMarkup { get; set; }

        /// <summary>True between BrtBeginCustomFilters and BrtEndCustomFilters.</summary>
        internal bool InCustomFilters { get; set; }

        internal bool HasUnsupportedContent { get; set; }

        internal void AddValue(string value) => _values.Add(value);
    }
}
