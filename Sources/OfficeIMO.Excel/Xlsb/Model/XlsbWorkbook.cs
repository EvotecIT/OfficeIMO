using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.Xlsb.Model {
    internal sealed class XlsbWorkbook {
        private readonly List<XlsbSheet> _worksheets = new List<XlsbSheet>();
        private readonly List<XlsbDefinedName> _definedNames = new List<XlsbDefinedName>();
        private Dictionary<uint, HashSet<string>>? _localNamesBySheet;
        private readonly List<XlsbExternalSheetReference> _externalSheetReferences = new List<XlsbExternalSheetReference>();
        private readonly List<bool> _selfSupportingLinks = new List<bool>();
        private readonly List<string?> _supportingLinkIds = new List<string?>();
        private readonly List<XlsbImportDiagnostic> _diagnostics = new List<XlsbImportDiagnostic>();
        private readonly List<XlsbPreservedRecordInfo> _preservedRecords = new List<XlsbPreservedRecordInfo>();

        internal XlsbWorkbook(byte[] originalPackageBytes, int maxPartBytes, long maxPackageBytes, int maxRecordCount) {
            OriginalPackageBytes = originalPackageBytes ?? throw new ArgumentNullException(nameof(originalPackageBytes));
            MaxPartBytes = maxPartBytes;
            MaxPackageBytes = maxPackageBytes;
            MaxRecordCount = maxRecordCount;
        }

        internal byte[] OriginalPackageBytes { get; }

        internal int MaxPartBytes { get; }

        internal long MaxPackageBytes { get; }

        internal int MaxRecordCount { get; set; }

        internal IReadOnlyList<XlsbSheet> Sheets => _worksheets;

        private bool? _hasMultilineText;

        /// <summary>Whether the decoded workbook has text that triggers Excel's automatic wrap format.</summary>
        internal bool HasMultilineText => _hasMultilineText ??= _worksheets.Any(sheet => sheet.Cells.Any(cell =>
            cell.Value is string text && (text.IndexOf('\r') >= 0 || text.IndexOf('\n') >= 0)));

        /// <summary>Formatting runs of rich shared strings, keyed by shared-string index.</summary>
        internal Dictionary<int, XlsbTextRun[]> SharedStringRuns { get; } = new();

        internal IReadOnlyList<XlsbSheet> Worksheets => _worksheets.Where(sheet => !sheet.IsChartSheet).ToArray();

        internal string? CodeName { get; set; }

        /// <summary>The password to modify and the read-only recommendation, or null when there is none or it can't be read.</summary>
        internal XlsbWriteReservation? WriteReservation { get; set; }

        internal bool HasUnreadableWriteReservation { get; set; }

        /// <summary>The BrtWbProp flags; zero when the workbook has no such record.</summary>
        internal uint PropertyFlags { get; set; }

        internal uint DefaultThemeVersion { get; set; }

        /// <summary>The compatibility version the workbook calculates with, when it states one.</summary>
        internal (uint WarnBelow, uint Set)? CompatibilityVersion { get; set; }

        internal Dictionary<string, XlsbProjectedPart> RelatedParts { get; } = new(StringComparer.OrdinalIgnoreCase);

        internal Dictionary<string, string> ProjectionPartUris { get; } = new(StringComparer.OrdinalIgnoreCase);

        internal string? VbaProjectPartName { get; set; }

        /// <summary>The custom XML data parts.</summary>
        internal List<string> CustomXmlParts { get; } = new();

        /// <summary>The parts listing the people who wrote threaded comments, with their workbook relationship ids.</summary>
        internal List<(string Id, string PartName)> PersonParts { get; } = new();

        /// <summary>The one-based cell-metadata blocks that mark an array formula as dynamic.</summary>
        internal HashSet<uint> DynamicArrayBlocks { get; set; } = new();

        /// <summary>The number of cell-metadata blocks, or null when a new one could change what a cell of the file names.</summary>
        internal uint? CellMetadataBlocks { get; set; } = 0U;

        /// <summary>The different errors such as #SPILL! that cells show, in the order the projection adds them to the cell metadata.</summary>
        internal List<RichValueError> RichErrors { get; } = new();

        /// <summary>
        /// The zero-based rich values that cells name when the workbook has pictures in cells or linked data types, whose parts the
        /// projection copies as they are; null when it has only <see cref="RichErrors"/>.
        /// </summary>
        internal List<uint>? CarriedRichValues { get; set; }

        /// <summary>The parts with rich values that the projection stands for, with their workbook relationships.</summary>
        internal List<(string Id, string Type, string PartName)> RichValueParts { get; } = new();

        /// <summary>
        /// By value-metadata block, the one-based position of its content in <see cref="CarriedRichValues"/> or else in
        /// <see cref="RichErrors"/>; 0 for other content.
        /// </summary>
        internal List<uint> ValueMetadataBlocks { get; } = new();

        /// <summary>Whether a value-metadata block names something besides a rich value, so that the blocks can't be written again.</summary>
        internal bool HasOtherValueMetadata { get; set; }

        /// <summary>Whether Excel can't open a worksheet because its extensions follow a conditional format directly. Any rewrite separates them.</summary>
        internal bool NeedsExtensionSeparators { get; set; }

        /// <summary>The position of <see cref="ValueMetadataBlocks"/> for a one-based value-metadata block, or 0.</summary>
        internal uint FindRichValue(uint block) => block >= 1U && block <= (uint)ValueMetadataBlocks.Count ? ValueMetadataBlocks[(int)block - 1] : 0U;

        /// <summary>The parts with the cell metadata and rich values, or null when the package has none.</summary>
        internal string? MetadataPartName { get; set; }

        internal string? RichValuesPartName { get; set; }

        internal string? RichStructuresPartName { get; set; }

        /// <summary>Whether the cell metadata or its rich values are damaged or too large to read, so that nothing can be added to them.</summary>
        internal bool HasUnreadableRichValues { get; set; }

        /// <summary>Whether a decoded array formula is dynamic, which the projection needs cell metadata for.</summary>
        internal bool HasDynamicArrays => _worksheets.Any(sheet => sheet.Cells.Any(cell => cell.IsDynamicArray && !string.IsNullOrWhiteSpace(cell.FormulaText)));

        internal string? ThemePartName { get; set; }

        /// <summary>Package-level core, extended and custom property XML, kept as read for projection.</summary>
        internal byte[]? CorePropertiesXml { get; set; }

        internal byte[]? ExtendedPropertiesXml { get; set; }

        internal byte[]? CustomPropertiesXml { get; set; }

        internal IReadOnlyList<XlsbDefinedName> DefinedNames => _definedNames;

        internal IReadOnlyList<XlsbExternalSheetReference> ExternalSheetReferences => _externalSheetReferences;

        internal IReadOnlyList<bool> SelfSupportingLinks => _selfSupportingLinks;

        /// <summary>The workbook relationship of each supporting link that names an External Link part, or null for other kinds.</summary>
        internal IReadOnlyList<string?> SupportingLinkIds => _supportingLinkIds;

        /// <summary>The decoded links to other workbooks, DDE topics and OLE objects, in the order of their numbers.</summary>
        internal List<XlsbExternalLink> ExternalLinks { get; } = new List<XlsbExternalLink>();

        /// <summary>The pivot caches the workbook lists: the number that pivot tables use, and the workbook relationship.</summary>
        internal List<(uint Id, string RelationshipId)> PivotCacheIds { get; } = new List<(uint, string)>();

        /// <summary>The pivot caches that could be decoded.</summary>
        internal List<XlsbPivotCache> PivotCaches { get; } = new List<XlsbPivotCache>();

        /// <summary>The slicer and timeline caches the workbook lists.</summary>
        internal List<(Biff12.XlsbFilterControlKind Kind, string RelationshipId)> FilterControlIds { get; } = new();

        /// <summary>The slicer and timeline caches, when all of them could be decoded.</summary>
        internal List<XlsbFilterControlPart> FilterControls { get; } = new();

        /// <summary>Whether the workbook has slicers or timelines that stay in their native parts only.</summary>
        internal bool HasUndecodedFilterControls { get; set; }

        /// <summary>Decoded parts with content that only their native form keeps.</summary>
        internal HashSet<string> PartiallyDecodedParts { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        /// <summary>The external link behind a reference of the external-sheet table, or null for a link of another kind or one that wasn't decoded.</summary>
        internal XlsbExternalLink? FindExternalLink(XlsbExternalSheetReference reference) =>
            reference.SupportingLinkIndex < _supportingLinkIds.Count && _supportingLinkIds[(int)reference.SupportingLinkIndex] is string id
                ? ExternalLinks.Find(link => link.RelationshipId == id) : null;

        internal IReadOnlyList<XlsbImportDiagnostic> Diagnostics => _diagnostics;

        internal IReadOnlyList<XlsbPreservedRecordInfo> PreservedRecords => _preservedRecords;

        internal int SharedStringCount { get; set; }

        internal bool Uses1904DateSystem { get; set; }

        /// <summary>The first workbook view's active tab (itabCur), when the source has a workbook view.</summary>
        internal uint? ActiveTab { get; set; }

        /// <summary>The first workbook view's first visible tab (itabFirst), when the source has a workbook view.</summary>
        internal uint? FirstSheet { get; set; }

        /// <summary>The first workbook window, when the source has a workbook view.</summary>
        internal XlsbWorkbookWindow? Window { get; set; }

        internal XlsbCalculationProperties? CalculationProperties { get; set; }

        internal XlsbWorkbookProtection? WorkbookProtection { get; set; }

        /// <summary>The record with salted password hashes in front of the protection, when the workbook has one.</summary>
        internal XlsbWorkbookProtection? StrongProtection { get; set; }

        /// <summary>Whether the protection has salted password hashes that could not be read or don't belong to it.</summary>
        internal bool HasUnreadableProtection => StrongProtection != null && !ReferenceEquals(StrongProtection, WorkbookProtection);

        internal XlsbStylesheet? Stylesheet { get; set; }

        internal string? StylesheetPartName { get; set; }

        /// <summary>Every decoded table in the workbook, keyed by its idList.</summary>
        internal Dictionary<uint, XlsbTable> Tables { get; } = new Dictionary<uint, XlsbTable>();

        internal void AddSheet(XlsbSheet worksheet) {
            _hasMultilineText = null;
            _worksheets.Add(worksheet);
        }

        internal void AddDefinedName(XlsbDefinedName definedName) {
            _definedNames.Add(definedName);
            _localNamesBySheet = null;
        }

        /// <summary>
        /// Whether a formula on the sheet would read the name as a local one. A workbook-scoped name (sheetIndex -1) has no
        /// local names of its own, and Excel writes its references to other workbook names without a sheet.
        /// </summary>
        internal bool HasLocalNameShadow(string name, int sheetIndex) {
            if (sheetIndex < 0) return false;
            if (_localNamesBySheet == null) {
                var bySheet = new Dictionary<uint, HashSet<string>>();
                foreach (XlsbDefinedName candidate in _definedNames) {
                    if (candidate.LocalSheetIndex == uint.MaxValue) continue;
                    if (!bySheet.TryGetValue(candidate.LocalSheetIndex, out HashSet<string>? names)) {
                        names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        bySheet.Add(candidate.LocalSheetIndex, names);
                    }
                    names.Add(candidate.Name);
                }
                _localNamesBySheet = bySheet;
            }
            return _localNamesBySheet.TryGetValue((uint)sheetIndex, out HashSet<string>? sheetNames) && sheetNames.Contains(name);
        }

        internal void AddExternalSheetReference(XlsbExternalSheetReference reference) => _externalSheetReferences.Add(reference);

        internal void AddSupportingLink(bool isSelf, string? relationshipId = null) {
            _selfSupportingLinks.Add(isSelf);
            _supportingLinkIds.Add(relationshipId);
        }

        internal void AddDiagnostic(XlsbImportDiagnostic diagnostic) => _diagnostics.Add(diagnostic);

        internal void AddPreservedRecord(XlsbPreservedRecordInfo record) => _preservedRecords.Add(record);
    }
}
