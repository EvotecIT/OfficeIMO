using OfficeIMO.Excel.Xlsb.Package;

namespace OfficeIMO.Excel.Xlsb.Model {
    /// <summary>A workbook sheet bundle and its decoded worksheet or chart-sheet content.</summary>
    internal sealed class XlsbSheet {
        private readonly List<XlsbCell> _cells = new List<XlsbCell>();
        private readonly List<XlsbRowInfo> _rows = new List<XlsbRowInfo>();
        private readonly List<XlsbColumnInfo> _columns = new List<XlsbColumnInfo>();
        private readonly List<XlsbCellRange> _mergedRanges = new List<XlsbCellRange>();
        private readonly List<XlsbHyperlink> _hyperlinks = new List<XlsbHyperlink>();
        private readonly List<OfficeXmlNode> _featureElements = new List<OfficeXmlNode>();

        internal XlsbSheet(string name, string relationshipId, uint tabId, uint state) {
            Name = name;
            RelationshipId = relationshipId;
            TabId = tabId;
            State = state;
        }

        internal bool IsChartSheet { get; set; }

        /// <summary>The settings of a chart sheet that could be read, as its SpreadsheetML root element.</summary>
        internal OfficeXmlNode ChartSheet { get; set; }

        internal string? DrawingRelationshipId { get; set; }

        /// <summary>The relationship id BrtLegacyDrawing stores when it names the VML drawing of the worksheet's comments.</summary>
        internal string? LegacyDrawingRelationshipId { get; set; }

        /// <summary>Whether BrtLegacyDrawing names a drawing that belongs to no notes, such as one with form controls.</summary>
        internal bool HasOtherLegacyDrawing { get; set; }

        /// <summary>The relationship of the drawing that belongs to no notes, or null when it can't be found.</summary>
        internal string? OtherLegacyDrawingId { get; set; }

        /// <summary>The worksheet's legacy comments, or null when it has no Comments part.</summary>
        internal XlsbComments? Comments { get; set; }

        /// <summary>The threaded comment parts, with their worksheet relationship ids.</summary>
        internal List<(string Id, string PartName)> ThreadedCommentParts { get; } = new();

        /// <summary>The printer-settings part the page setup refers to.</summary>
        internal string? PrinterSettingsPartName { get; set; }

        /// <summary>The relationship id BrtLegacyDrawingHF stores for the header and footer pictures.</summary>
        internal string? HeaderPicturesRelationshipId { get; set; }

        /// <summary>The VML drawing part that holds the header and footer pictures.</summary>
        internal string? HeaderPicturesPartName { get; set; }

        /// <summary>The package path of the drawing part a sheet's BrtDrawing links, once its relationship is resolved.</summary>
        internal string? DrawingPartName { get; set; }

        internal string Name { get; }

        internal string RelationshipId { get; }

        internal uint TabId { get; }

        internal uint State { get; }

        internal string? PartName { get; set; }

        internal IReadOnlyList<OfficeIMO.Excel.Xlsb.Biff12.XlsbFormulaGroup> FormulaGroups { get; set; } = Array.Empty<OfficeIMO.Excel.Xlsb.Biff12.XlsbFormulaGroup>();

        internal IReadOnlyList<XlsbCell> Cells => _cells;

        internal IReadOnlyList<XlsbRowInfo> Rows => _rows;

        internal IReadOnlyList<XlsbColumnInfo> Columns => _columns;

        internal IReadOnlyList<XlsbCellRange> MergedRanges => _mergedRanges;

        internal IReadOnlyList<XlsbHyperlink> Hyperlinks => _hyperlinks;

        internal IReadOnlyDictionary<string, XlsbPackageRelationship> Relationships { get; set; } =
            new Dictionary<string, XlsbPackageRelationship>(StringComparer.Ordinal);

        internal XlsbCellRange? UsedRange { get; set; }

        internal XlsbWorksheetProperties? Properties { get; set; }

        internal XlsbWorksheetFormatInfo? FormatInfo { get; set; }

        internal XlsbPaneInfo? Pane { get; set; }

        internal bool? ShowGridLines { get; set; }

        /// <summary>The primary window's view settings and selections, when the sheet has a readable view.</summary>
        internal XlsbSheetView? View { get; set; }

        /// <summary>Whether the primary window's sheet view selects this tab (fSelected), when the sheet has a view.</summary>
        internal bool? TabSelected { get; set; }

        internal XlsbWorksheetProtection? Protection { get; set; }

        /// <summary>The settings and the salted password hash of the record in front of the protection, when the sheet has one.</summary>
        internal (byte[] Settings, Biff12.XlsbPasswordHash Password)? StrongProtection { get; set; }

        /// <summary>Whether the protection has a salted password hash that could not be read or doesn't belong to it.</summary>
        internal bool HasUnreadableProtection => StrongProtection is { } strong && (strong.Settings.Length == 0 || strong.Password != Protection?.Password);

        internal XlsbAutoFilter? AutoFilter { get; set; }

        internal XlsbPrintOptions? PrintOptions { get; set; }

        internal XlsbPageMargins? PageMargins { get; set; }

        internal XlsbPageSetup? PageSetup { get; set; }

        internal XlsbHeaderFooter? HeaderFooter { get; set; }

        internal void AddCell(XlsbCell cell) => _cells.Add(cell);

        internal void AddRow(XlsbRowInfo row) => _rows.Add(row);

        internal void AddColumn(XlsbColumnInfo column) => _columns.Add(column);

        internal void AddMergedRange(XlsbCellRange range) => _mergedRanges.Add(range);

        internal void AddHyperlink(XlsbHyperlink hyperlink) => _hyperlinks.Add(hyperlink);

        /// <summary>
        /// Worksheet children decoded from BIFF12 record blocks that project directly to SpreadsheetML, such as page
        /// breaks or ignored-error ranges. The rewrite compares the document model against these to keep unchanged records.
        /// </summary>
        /// <summary>True when the native sort order holds conditions the projection leaves out.</summary>
        internal bool HasUnprojectedSortState { get; set; }

        /// <summary>True when an allowed edit range is for named users or can't be read.</summary>
        internal bool HasUnprojectedProtectedRanges { get; set; }

        /// <summary>The elements of the scenarios, consolidation or watched cells that could not be read and stay native records.</summary>
        internal HashSet<string> UnreadAnalysis { get; } = new(StringComparer.Ordinal);

        /// <summary>The pivot tables that could be decoded.</summary>
        internal List<XlsbPivotTable> PivotTables { get; } = new List<XlsbPivotTable>();

        /// <summary>The relationships of the worksheet's slicers and timelines.</summary>
        internal List<(Biff12.XlsbFilterControlKind Kind, string RelationshipId)> FilterControlIds { get; } = new();

        /// <summary>The slicers and timelines of the worksheet, when those of the workbook could be decoded.</summary>
        internal List<XlsbFilterControlPart> FilterControls { get; } = new();

        internal IReadOnlyList<OfficeXmlNode> FeatureElements => _featureElements;

        internal void AddFeatureElement(OfficeXmlNode element) => _featureElements.Add(element);

        /// <summary>True when the source holds data validations that could not be decoded, so its native records may only be copied unchanged.</summary>
        internal bool HasUndecodedDataValidations { get; set; }

        /// <summary>Whether a drop-down list has a source that Excel refuses, which no other file type may get.</summary>
        internal bool HasRefusedLists { get; set; }

        /// <summary>
        /// True when the worksheet has conditional formatting that is kept as native records without a projection, such as
        /// Office 2010 rule extensions; replacing the projected collections would then lose or orphan that content.
        /// </summary>
        internal bool HasUnprojectedConditionalFormatting { get; set; }

        /// <summary>True when some sparklines are kept as native records only.</summary>
        internal bool HasUnprojectedSparklines { get; set; }

        /// <summary>Tables decoded from the worksheet's Table parts, keyed by their worksheet relationship id.</summary>
        internal Dictionary<string, XlsbTable> Tables { get; } = new Dictionary<string, XlsbTable>(StringComparer.Ordinal);

        /// <summary>True when a listed Table part could not be read, which keeps the worksheet's tables native.</summary>
        internal bool HasUnreadableTables { get; set; }
    }
}
