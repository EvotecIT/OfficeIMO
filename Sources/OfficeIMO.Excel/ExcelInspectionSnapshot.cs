namespace OfficeIMO.Excel {
    /// <summary>
    /// Immutable workbook inspection snapshot exposed by OfficeIMO.Excel for downstream integrations.
    /// </summary>
    public sealed class ExcelWorkbookInfo {
        private readonly List<ExcelWorksheetInfo> _worksheets = new List<ExcelWorksheetInfo>();
        private readonly List<ExcelNamedRangeInspectionInfo> _namedRanges = new List<ExcelNamedRangeInspectionInfo>();

        /// <summary>
        /// Workbook title, when present in package properties.
        /// </summary>
        public string? Title { get; internal set; }

        /// <summary>Workbook creator, when present in package properties.</summary>
        public string? Author { get; internal set; }

        /// <summary>Workbook subject, when present in package properties.</summary>
        public string? Subject { get; internal set; }

        /// <summary>Workbook keywords, when present in package properties.</summary>
        public string? Keywords { get; internal set; }

        /// <summary>
        /// File path associated with the workbook, when the document was created from a path.
        /// </summary>
        public string? FilePath { get; internal set; }

        /// <summary>
        /// Workbook date system used to interpret numeric date serials.
        /// </summary>
        public ExcelDateSystem DateSystem { get; internal set; } = ExcelDateSystem.NineteenHundred;

        /// <summary>
        /// Zero-based active worksheet index, when present.
        /// </summary>
        public int? ActiveWorksheetIndex { get; internal set; }

        /// <summary>
        /// Active worksheet name, when present.
        /// </summary>
        public string? ActiveWorksheetName { get; internal set; }

        /// <summary>
        /// Worksheets in workbook order.
        /// </summary>
        public IReadOnlyList<ExcelWorksheetInfo> Worksheets => _worksheets;

        /// <summary>
        /// Workbook and sheet-local named ranges discovered during inspection.
        /// </summary>
        public IReadOnlyList<ExcelNamedRangeInspectionInfo> NamedRanges => _namedRanges;

        /// <summary>
        /// Number of package parts related to Excel slicers discovered during inspection.
        /// </summary>
        public int SlicerPartCount { get; internal set; }

        /// <summary>
        /// Number of package parts related to Excel timelines discovered during inspection.
        /// </summary>
        public int TimelinePartCount { get; internal set; }

        /// <summary>
        /// Number of OfficeIMO-owned slicer binding metadata parts discovered during inspection.
        /// These parts are not native Excel slicer caches or UI objects.
        /// </summary>
        public int SlicerBindingMetadataPartCount { get; internal set; }

        /// <summary>
        /// Number of OfficeIMO-owned timeline binding metadata parts discovered during inspection.
        /// These parts are not native Excel timeline caches or UI objects.
        /// </summary>
        public int TimelineBindingMetadataPartCount { get; internal set; }

        /// <summary>
        /// Number of package parts related to workbook connections discovered during inspection.
        /// </summary>
        public int ConnectionPartCount { get; internal set; }

        /// <summary>
        /// Number of package parts related to worksheet query tables discovered during inspection.
        /// </summary>
        public int QueryTablePartCount { get; internal set; }

        /// <summary>
        /// Number of chart package parts discovered during inspection.
        /// </summary>
        public int ChartPartCount { get; internal set; }

        /// <summary>
        /// Number of pivot-table package parts discovered during inspection.
        /// </summary>
        public int PivotTablePartCount { get; internal set; }

        /// <summary>
        /// Whether slicer package parts were discovered.
        /// </summary>
        public bool HasSlicers => SlicerPartCount > 0;

        /// <summary>
        /// Whether timeline package parts were discovered.
        /// </summary>
        public bool HasTimelines => TimelinePartCount > 0;

        /// <summary>
        /// Whether OfficeIMO-owned slicer binding metadata was discovered.
        /// </summary>
        public bool HasSlicerBindingMetadata => SlicerBindingMetadataPartCount > 0;

        /// <summary>
        /// Whether OfficeIMO-owned timeline binding metadata was discovered.
        /// </summary>
        public bool HasTimelineBindingMetadata => TimelineBindingMetadataPartCount > 0;

        /// <summary>
        /// Whether workbook connection package parts were discovered.
        /// </summary>
        public bool HasConnections => ConnectionPartCount > 0;

        /// <summary>
        /// Whether worksheet query-table package parts were discovered.
        /// </summary>
        public bool HasQueryTables => QueryTablePartCount > 0;

        /// <summary>
        /// Whether chart package parts were discovered.
        /// </summary>
        public bool HasCharts => ChartPartCount > 0;

        /// <summary>
        /// Whether pivot-table package parts were discovered.
        /// </summary>
        public bool HasPivotTables => PivotTablePartCount > 0;

        internal void AddSheet(ExcelWorksheetInfo worksheet) {
            ArgumentNullException.ThrowIfNull(worksheet);
            _worksheets.Add(worksheet);
        }

        internal void AddNamedRange(ExcelNamedRangeInspectionInfo namedRange) {
            ArgumentNullException.ThrowIfNull(namedRange);
            _namedRanges.Add(namedRange);
        }
    }

    /// <summary>
    /// Immutable worksheet inspection snapshot.
    /// </summary>
    public sealed class ExcelWorksheetInfo {
        private readonly List<ExcelCellInfo> _cells = new List<ExcelCellInfo>();
        private readonly List<ExcelMergedRangeInfo> _mergedRanges = new List<ExcelMergedRangeInfo>();
        private readonly List<ExcelColumnInfo> _columns = new List<ExcelColumnInfo>();
        private readonly List<ExcelRowInfo> _rows = new List<ExcelRowInfo>();
        private readonly List<ExcelDataValidationInspectionInfo> _validations = new List<ExcelDataValidationInspectionInfo>();
        private readonly List<ExcelTableInspectionInfo> _tables = new List<ExcelTableInspectionInfo>();
        private readonly List<ExcelThreadedCommentInfo> _threadedComments = new List<ExcelThreadedCommentInfo>();

        /// <summary>
        /// Worksheet name.
        /// </summary>
        public string Name { get; internal set; } = string.Empty;

        /// <summary>Number of standard and Office extension conditional-formatting rules captured with this worksheet.</summary>
        public int ConditionalFormattingRuleCount { get; internal set; }

        /// <summary>
        /// Zero-based worksheet index in workbook order.
        /// </summary>
        public int Index { get; internal set; }

        /// <summary>
        /// Whether the worksheet is hidden.
        /// </summary>
        public bool Hidden { get; internal set; }
        /// <summary>Loaded Open XML worksheet state token: <c>visible</c>, <c>hidden</c>, or <c>veryHidden</c>. Defaults to <c>visible</c> when the state is absent.</summary>
        public string VisibilityState { get; internal set; } = "visible";

        /// <summary>
        /// Whether the worksheet is the workbook's active worksheet.
        /// </summary>
        public bool IsActive { get; internal set; }

        /// <summary>
        /// Whether the worksheet is displayed right-to-left.
        /// </summary>
        public bool RightToLeft { get; internal set; }

        /// <summary>
        /// Whether worksheet gridlines are visible.
        /// </summary>
        public bool ShowGridlines { get; internal set; } = true;

        /// <summary>
        /// Worksheet view mode, when present.
        /// </summary>
        public string? View { get; internal set; }

        /// <summary>
        /// Active worksheet zoom percentage, when present.
        /// </summary>
        public uint? ZoomScale { get; internal set; }

        /// <summary>
        /// Normal-view worksheet zoom percentage, when present.
        /// </summary>
        public uint? ZoomScaleNormal { get; internal set; }

        /// <summary>
        /// Worksheet tab color in ARGB hexadecimal form, when present.
        /// </summary>
        public string? TabColorArgb { get; internal set; }

        /// <summary>
        /// Whether row summary controls appear below grouped rows, when specified.
        /// </summary>
        public bool? OutlineSummaryBelow { get; internal set; }

        /// <summary>
        /// Whether column summary controls appear to the right of grouped columns, when specified.
        /// </summary>
        public bool? OutlineSummaryRight { get; internal set; }

        /// <summary>
        /// Number of frozen rows detected on the worksheet.
        /// </summary>
        public int FrozenRowCount { get; internal set; }

        /// <summary>
        /// Number of frozen columns detected on the worksheet.
        /// </summary>
        public int FrozenColumnCount { get; internal set; }

        /// <summary>
        /// Used-range address in A1 notation.
        /// </summary>
        public string UsedRangeA1 { get; internal set; } = "A1:A1";

        /// <summary>
        /// Non-empty cells discovered during inspection.
        /// </summary>
        public IReadOnlyList<ExcelCellInfo> Cells => _cells;

        /// <summary>
        /// Merged ranges discovered during inspection.
        /// </summary>
        public IReadOnlyList<ExcelMergedRangeInfo> MergedRanges => _mergedRanges;

        /// <summary>
        /// Explicit column definitions discovered during inspection.
        /// </summary>
        public IReadOnlyList<ExcelColumnInfo> Columns => _columns;

        /// <summary>
        /// Explicit row definitions discovered during inspection.
        /// </summary>
        public IReadOnlyList<ExcelRowInfo> Rows => _rows;

        /// <summary>
        /// Worksheet data validations discovered during inspection.
        /// </summary>
        public IReadOnlyList<ExcelDataValidationInspectionInfo> Validations => _validations;

        /// <summary>
        /// Worksheet-level auto filter discovered during inspection, when present.
        /// </summary>
        public ExcelAutoFilterInspectionInfo? AutoFilter { get; internal set; }

        /// <summary>
        /// Worksheet protection discovered during inspection, when present.
        /// </summary>
        public ExcelWorksheetProtectionInfo? Protection { get; internal set; }

        /// <summary>
        /// Tables discovered on the worksheet.
        /// </summary>
        public IReadOnlyList<ExcelTableInspectionInfo> Tables => _tables;

        /// <summary>
        /// Threaded comments discovered on the worksheet.
        /// </summary>
        public IReadOnlyList<ExcelThreadedCommentInfo> ThreadedComments => _threadedComments;

        internal void AddCell(ExcelCellInfo cell) {
            ArgumentNullException.ThrowIfNull(cell);
            _cells.Add(cell);
        }

        internal void AddMergedRange(ExcelMergedRangeInfo mergedRange) {
            ArgumentNullException.ThrowIfNull(mergedRange);
            _mergedRanges.Add(mergedRange);
        }

        internal void AddColumn(ExcelColumnInfo column) {
            ArgumentNullException.ThrowIfNull(column);
            _columns.Add(column);
        }

        internal void AddRow(ExcelRowInfo row) {
            ArgumentNullException.ThrowIfNull(row);
            _rows.Add(row);
        }

        internal void AddValidation(ExcelDataValidationInspectionInfo validation) {
            ArgumentNullException.ThrowIfNull(validation);
            _validations.Add(validation);
        }

        internal void AddTable(ExcelTableInspectionInfo table) {
            ArgumentNullException.ThrowIfNull(table);
            _tables.Add(table);
        }

        internal void AddThreadedComment(ExcelThreadedCommentInfo comment) {
            ArgumentNullException.ThrowIfNull(comment);
            _threadedComments.Add(comment);
        }
    }

    /// <summary>
    /// Immutable worksheet-protection metadata discovered during inspection.
    /// </summary>
    public sealed class ExcelWorksheetProtectionInfo {
        /// <summary>
        /// Whether selecting locked cells is allowed.
        /// </summary>
        public bool AllowSelectLockedCells { get; internal set; }

        /// <summary>
        /// Whether selecting unlocked cells is allowed.
        /// </summary>
        public bool AllowSelectUnlockedCells { get; internal set; }

        /// <summary>
        /// Whether formatting cells is allowed.
        /// </summary>
        public bool AllowFormatCells { get; internal set; }

        /// <summary>
        /// Whether formatting columns is allowed.
        /// </summary>
        public bool AllowFormatColumns { get; internal set; }

        /// <summary>
        /// Whether formatting rows is allowed.
        /// </summary>
        public bool AllowFormatRows { get; internal set; }

        /// <summary>
        /// Whether inserting columns is allowed.
        /// </summary>
        public bool AllowInsertColumns { get; internal set; }

        /// <summary>
        /// Whether inserting rows is allowed.
        /// </summary>
        public bool AllowInsertRows { get; internal set; }

        /// <summary>
        /// Whether inserting hyperlinks is allowed.
        /// </summary>
        public bool AllowInsertHyperlinks { get; internal set; }

        /// <summary>
        /// Whether deleting columns is allowed.
        /// </summary>
        public bool AllowDeleteColumns { get; internal set; }

        /// <summary>
        /// Whether deleting rows is allowed.
        /// </summary>
        public bool AllowDeleteRows { get; internal set; }

        /// <summary>
        /// Whether sorting is allowed.
        /// </summary>
        public bool AllowSort { get; internal set; }

        /// <summary>
        /// Whether AutoFilter interaction is allowed.
        /// </summary>
        public bool AllowAutoFilter { get; internal set; }

        /// <summary>
        /// Whether PivotTable interaction is allowed.
        /// </summary>
        public bool AllowPivotTables { get; internal set; }
    }

    /// <summary>
    /// Immutable worksheet data-validation metadata discovered during inspection.
    /// </summary>
    public sealed class ExcelDataValidationInspectionInfo {
        private readonly List<string> _a1Ranges = new List<string>();

        /// <summary>
        /// Validation type such as <c>list</c> or <c>whole</c>.
        /// </summary>
        public string? Type { get; internal set; }

        /// <summary>
        /// Validation operator, when present.
        /// </summary>
        public string? Operator { get; internal set; }

        /// <summary>
        /// Whether blank values are allowed.
        /// </summary>
        public bool AllowBlank { get; internal set; }

        /// <summary>
        /// Whether Excel hides the in-cell dropdown for a list validation.
        /// </summary>
        public bool SuppressDropDown { get; internal set; }

        /// <summary>
        /// Formula1 text stored by Excel, when present.
        /// </summary>
        public string? Formula1 { get; internal set; }

        /// <summary>
        /// Formula2 text stored by Excel, when present.
        /// </summary>
        public string? Formula2 { get; internal set; }

        /// <summary>Whether Excel displays the input prompt.</summary>
        public bool ShowInputMessage { get; internal set; }

        /// <summary>Input prompt title.</summary>
        public string? PromptTitle { get; internal set; }

        /// <summary>Input prompt text.</summary>
        public string? Prompt { get; internal set; }

        /// <summary>Whether Excel displays a validation error.</summary>
        public bool ShowErrorMessage { get; internal set; }

        /// <summary>Validation error title.</summary>
        public string? ErrorTitle { get; internal set; }

        /// <summary>Validation error text.</summary>
        public string? Error { get; internal set; }

        /// <summary>Validation error style token.</summary>
        public string? ErrorStyle { get; internal set; }

        /// <summary>
        /// All A1 ranges targeted by the validation.
        /// </summary>
        public IReadOnlyList<string> A1Ranges => _a1Ranges;

        internal void AddRange(string a1Range) {
            ArgumentException.ThrowIfNullOrWhiteSpace(a1Range);

            _a1Ranges.Add(a1Range);
        }
    }

    /// <summary>
    /// Immutable cell inspection snapshot.
    /// </summary>
    public sealed class ExcelCellInfo {
        /// <summary>
        /// One-based row index.
        /// </summary>
        public int Row { get; internal set; }

        /// <summary>
        /// One-based column index.
        /// </summary>
        public int Column { get; internal set; }

        /// <summary>
        /// Typed cell value as interpreted by OfficeIMO's read model.
        /// </summary>
        public object? Value { get; internal set; }

        /// <summary>
        /// Formula text without a guaranteed leading equals sign.
        /// </summary>
        public string? Formula { get; internal set; }

        /// <summary>Formula text stored on the loaded cell before shared-formula expansion. Legacy input may have a normalized OOXML backing model.</summary>
        public string? StoredFormula { get; internal set; }
        /// <summary>Loaded Open XML formula type token, such as <c>shared</c> or <c>array</c>; <c>normal</c> when a formula has no explicit type, or null when no formula exists.</summary>
        public string? FormulaKind { get; internal set; }
        /// <summary>Whether the loaded cell has a saved value element, including an explicitly empty cache.</summary>
        public bool HasStoredValue { get; internal set; }
        /// <summary>Uninterpreted saved value text. For formula cells this is the saved cache, not a freshly calculated result.</summary>
        public string? StoredValue { get; internal set; }
        /// <summary>Loaded Open XML cell data type token, or <c>n</c> when the type is absent, including cells without a stored value.</summary>
        public string StoredValueType { get; internal set; } = "n";

        /// <summary>
        /// OpenXML style index currently backing the cell, when present.
        /// </summary>
        public uint? StyleIndex { get; internal set; }

        /// <summary>
        /// Resolved OfficeIMO style metadata for the cell, when available.
        /// </summary>
        public ExcelCellStyleInfo? Style { get; internal set; }

        /// <summary>
        /// Hyperlink metadata attached to the cell, when present.
        /// </summary>
        public ExcelHyperlinkInfo? Hyperlink { get; internal set; }

        /// <summary>
        /// Comment metadata attached to the cell, when present.
        /// </summary>
        public ExcelCommentInspectionInfo? Comment { get; internal set; }

        /// <summary>
        /// Threaded comment metadata attached to the cell, when present.
        /// </summary>
        public ExcelThreadedCommentInfo? ThreadedComment { get; internal set; }

        /// <summary>Rich inline text runs attached to the cell, when present.</summary>
        public IReadOnlyList<ExcelRichTextRun> RichTextRuns { get; internal set; } = Array.Empty<ExcelRichTextRun>();
    }

    /// <summary>
    /// Immutable comment metadata discovered during inspection.
    /// </summary>
    public sealed class ExcelCommentInspectionInfo {
        /// <summary>
        /// Comment author display name, when available.
        /// </summary>
        public string? Author { get; internal set; }

        /// <summary>
        /// Comment text content.
        /// </summary>
        public string Text { get; internal set; } = string.Empty;

        /// <summary>
        /// Rich text runs for the comment body, when present.
        /// </summary>
        public IReadOnlyList<ExcelRichTextRun> RichTextRuns { get; internal set; } = Array.Empty<ExcelRichTextRun>();
    }

    /// <summary>
    /// Immutable threaded comment metadata discovered during inspection.
    /// </summary>
    public sealed class ExcelThreadedCommentInfo {
        /// <summary>
        /// Worksheet name that owns the threaded comment.
        /// </summary>
        public string SheetName { get; internal set; } = string.Empty;

        /// <summary>
        /// Cell reference in A1 notation.
        /// </summary>
        public string CellReference { get; internal set; } = string.Empty;

        /// <summary>
        /// Comment identifier, when present.
        /// </summary>
        public string? Id { get; internal set; }

        /// <summary>
        /// Parent comment identifier for replies, when present.
        /// </summary>
        public string? ParentId { get; internal set; }

        /// <summary>
        /// Person identifier from the threaded comment part.
        /// </summary>
        public string? PersonId { get; internal set; }

        /// <summary>
        /// Resolved author display name from workbook person metadata, when available.
        /// </summary>
        public string? Author { get; internal set; }

        /// <summary>
        /// Threaded comment text content.
        /// </summary>
        public string Text { get; internal set; } = string.Empty;

        /// <summary>
        /// Timestamp stored by Excel for the threaded comment, when present.
        /// </summary>
        public DateTime? Date { get; internal set; }

        /// <summary>
        /// Whether the threaded comment is marked done or resolved.
        /// </summary>
        public bool Done { get; internal set; }
    }

    /// <summary>
    /// Immutable merge-range inspection snapshot.
    /// </summary>
    public sealed class ExcelMergedRangeInfo {
        /// <summary>
        /// Merged range in A1 notation.
        /// </summary>
        public string A1Range { get; internal set; } = string.Empty;

        /// <summary>
        /// One-based starting row of the merge.
        /// </summary>
        public int StartRow { get; internal set; }

        /// <summary>
        /// One-based ending row of the merge.
        /// </summary>
        public int EndRow { get; internal set; }

        /// <summary>
        /// One-based starting column of the merge.
        /// </summary>
        public int StartColumn { get; internal set; }

        /// <summary>
        /// One-based ending column of the merge.
        /// </summary>
        public int EndColumn { get; internal set; }
    }

    /// <summary>
    /// Immutable explicit column metadata discovered during inspection.
    /// </summary>
    public sealed class ExcelColumnInfo {
        /// <summary>
        /// One-based starting column index covered by the definition.
        /// </summary>
        public int StartIndex { get; internal set; }

        /// <summary>
        /// One-based ending column index covered by the definition.
        /// </summary>
        public int EndIndex { get; internal set; }

        /// <summary>
        /// Excel column width in character units, when explicitly set.
        /// </summary>
        public ExcelColumnWidth? Width => StoredWidth is double value ? ExcelColumnWidth.Characters(value) : (ExcelColumnWidth?)null;

        /// <summary>Native character width retained exactly for format codecs.</summary>
        internal double? StoredWidth { get; set; }

        /// <summary>
        /// Whether the definition represents a hidden column range.
        /// </summary>
        public bool Hidden { get; internal set; }

        /// <summary>
        /// Whether the width was explicitly customized.
        /// </summary>
        public bool CustomWidth { get; internal set; }

        /// <summary>
        /// Open XML style index assigned to the column definition, when present.
        /// </summary>
        public uint? StyleIndex { get; internal set; }

        /// <summary>
        /// Excel outline level for grouped columns, when set.
        /// </summary>
        public byte? OutlineLevel { get; internal set; }

        /// <summary>
        /// Whether this column range carries Excel's collapsed outline marker.
        /// </summary>
        public bool Collapsed { get; internal set; }
    }

    /// <summary>
    /// Immutable explicit row metadata discovered during inspection.
    /// </summary>
    public sealed class ExcelRowInfo {
        /// <summary>
        /// One-based row index.
        /// </summary>
        public int Index { get; internal set; }

        /// <summary>
        /// Row height in points, when explicitly set.
        /// </summary>
        public ExcelColumnWidth? Height => StoredHeight is double value ? ExcelColumnWidth.Length(OfficeLength.Points(value)) : (ExcelColumnWidth?)null;

        /// <summary>Native point height retained exactly for format codecs.</summary>
        internal double? StoredHeight { get; set; }

        /// <summary>
        /// Whether the row is hidden.
        /// </summary>
        public bool Hidden { get; internal set; }

        /// <summary>
        /// Whether the height was explicitly customized.
        /// </summary>
        public bool CustomHeight { get; internal set; }

        /// <summary>
        /// Whether the row has an explicit row style.
        /// </summary>
        public bool CustomFormat { get; internal set; }

        /// <summary>
        /// Open XML style index assigned to the row definition, when present.
        /// </summary>
        public uint? StyleIndex { get; internal set; }

        /// <summary>
        /// Excel outline level for grouped rows, when set.
        /// </summary>
        public byte? OutlineLevel { get; internal set; }

        /// <summary>
        /// Whether this row carries Excel's collapsed outline marker.
        /// </summary>
        public bool Collapsed { get; internal set; }
    }

    /// <summary>
    /// Immutable auto-filter metadata discovered during inspection.
    /// </summary>
    public sealed class ExcelAutoFilterInspectionInfo {
        private readonly List<ExcelFilterColumnInfo> _columns = new List<ExcelFilterColumnInfo>();

        /// <summary>
        /// Filtered range in A1 notation.
        /// </summary>
        public string A1Range { get; internal set; } = string.Empty;

        /// <summary>
        /// One-based starting row of the filter range.
        /// </summary>
        public int StartRow { get; internal set; }

        /// <summary>
        /// One-based ending row of the filter range.
        /// </summary>
        public int EndRow { get; internal set; }

        /// <summary>
        /// One-based starting column of the filter range.
        /// </summary>
        public int StartColumn { get; internal set; }

        /// <summary>
        /// One-based ending column of the filter range.
        /// </summary>
        public int EndColumn { get; internal set; }

        /// <summary>
        /// Filter criteria defined per relative column.
        /// </summary>
        public IReadOnlyList<ExcelFilterColumnInfo> Columns => _columns;

        internal void AddColumn(ExcelFilterColumnInfo column) {
            ArgumentNullException.ThrowIfNull(column);
            _columns.Add(column);
        }
    }

    /// <summary>
    /// Immutable filter-column metadata discovered during inspection.
    /// </summary>
    public sealed class ExcelFilterColumnInfo {
        private readonly List<string> _values = new List<string>();

        /// <summary>
        /// Zero-based column identifier relative to the filter range.
        /// </summary>
        public int ColumnId { get; internal set; }

        /// <summary>
        /// Explicit visible values recorded by the source workbook for this filter.
        /// </summary>
        public IReadOnlyList<string> Values => _values;

        /// <summary>
        /// Custom filter predicates recorded for this column, when present.
        /// </summary>
        public ExcelCustomFiltersInfo? CustomFilters { get; internal set; }

        internal void AddValue(string value) {
            _values.Add(value ?? string.Empty);
        }
    }

    /// <summary>
    /// Immutable custom-filter metadata discovered during inspection.
    /// </summary>
    public sealed class ExcelCustomFiltersInfo {
        private readonly List<ExcelCustomFilterConditionInfo> _conditions = new List<ExcelCustomFilterConditionInfo>();

        /// <summary>
        /// Whether all custom-filter conditions must match.
        /// </summary>
        public bool MatchAll { get; internal set; }

        /// <summary>
        /// Individual custom-filter conditions.
        /// </summary>
        public IReadOnlyList<ExcelCustomFilterConditionInfo> Conditions => _conditions;

        internal void AddCondition(ExcelCustomFilterConditionInfo condition) {
            ArgumentNullException.ThrowIfNull(condition);
            _conditions.Add(condition);
        }
    }

    /// <summary>
    /// Immutable single custom-filter predicate discovered during inspection.
    /// </summary>
    public sealed class ExcelCustomFilterConditionInfo {
        /// <summary>
        /// Custom-filter operator name, when present.
        /// </summary>
        public string? Operator { get; internal set; }

        /// <summary>
        /// Comparison value stored in the workbook.
        /// </summary>
        public string Value { get; internal set; } = string.Empty;
    }

    /// <summary>
    /// Immutable table metadata discovered during inspection.
    /// </summary>
    public sealed class ExcelTableInspectionInfo {
        private readonly List<ExcelTableColumnInspectionInfo> _columns = new List<ExcelTableColumnInspectionInfo>();

        /// <summary>
        /// Table name.
        /// </summary>
        public string Name { get; internal set; } = string.Empty;

        /// <summary>
        /// Table range in A1 notation.
        /// </summary>
        public string A1Range { get; internal set; } = string.Empty;

        /// <summary>
        /// One-based starting row of the table range.
        /// </summary>
        public int StartRow { get; internal set; }

        /// <summary>
        /// One-based ending row of the table range.
        /// </summary>
        public int EndRow { get; internal set; }

        /// <summary>
        /// One-based starting column of the table range.
        /// </summary>
        public int StartColumn { get; internal set; }

        /// <summary>
        /// One-based ending column of the table range.
        /// </summary>
        public int EndColumn { get; internal set; }

        /// <summary>
        /// Table style name, when present.
        /// </summary>
        public string? StyleName { get; internal set; }

        /// <summary>
        /// Whether the table has a header row.
        /// </summary>
        public bool HasHeaderRow { get; internal set; }

        /// <summary>
        /// Whether the table shows a totals/footer row.
        /// </summary>
        public bool TotalsRowShown { get; internal set; }

        /// <summary>
        /// Table-scoped auto filter metadata, when present.
        /// </summary>
        public ExcelAutoFilterInspectionInfo? AutoFilter { get; internal set; }

        /// <summary>
        /// Table columns discovered during inspection.
        /// </summary>
        public IReadOnlyList<ExcelTableColumnInspectionInfo> Columns => _columns;

        internal void AddColumn(ExcelTableColumnInspectionInfo column) {
            ArgumentNullException.ThrowIfNull(column);
            _columns.Add(column);
        }
    }

    /// <summary>
    /// Immutable table-column metadata discovered during inspection.
    /// </summary>
    public sealed class ExcelTableColumnInspectionInfo {
        /// <summary>
        /// One-based table column ordinal.
        /// </summary>
        public int Index { get; internal set; }

        /// <summary>
        /// Column name shown in the table header.
        /// </summary>
        public string Name { get; internal set; } = string.Empty;

        /// <summary>
        /// Totals-row function assigned to the column, when present.
        /// </summary>
        public string? TotalsRowFunction { get; internal set; }
    }

    /// <summary>
    /// Immutable named-range inspection snapshot.
    /// </summary>
    public sealed class ExcelNamedRangeInspectionInfo {
        /// <summary>
        /// Defined name.
        /// </summary>
        public string Name { get; internal set; } = string.Empty;

        /// <summary>
        /// Referenced A1 range or formula text stored for the name.
        /// </summary>
        public string ReferenceA1 { get; internal set; } = string.Empty;

        /// <summary>
        /// Sheet name for a local defined name, or <see langword="null"/> for workbook-global names.
        /// </summary>
        public string? SheetName { get; internal set; }

        /// <summary>
        /// Whether the name is an Excel built-in such as <c>_xlnm.Print_Area</c>.
        /// </summary>
        public bool IsBuiltIn { get; internal set; }
    }

    /// <summary>
    /// Immutable style metadata resolved for a cell.
    /// </summary>
    public sealed partial class ExcelCellStyleInfo {
        /// <summary>
        /// Original style index.
        /// </summary>
        public uint StyleIndex { get; internal set; }

        /// <summary>
        /// Number format identifier referenced by the style.
        /// </summary>
        public uint NumberFormatId { get; internal set; }

        /// <summary>
        /// Resolved number format code, when available.
        /// </summary>
        public string? NumberFormatCode { get; internal set; }

        /// <summary>
        /// Whether the number format looks date-like.
        /// </summary>
        public bool IsDateLike { get; internal set; }

        /// <summary>
        /// Whether the font is bold.
        /// </summary>
        public bool Bold { get; internal set; }

        /// <summary>
        /// Whether the font is italic.
        /// </summary>
        public bool Italic { get; internal set; }

        /// <summary>
        /// Whether the font is underlined.
        /// </summary>
        public bool Underline { get; internal set; }

        /// <summary>
        /// Native Excel underline variant, when specified.
        /// </summary>
        public ExcelUnderlineStyle? UnderlineStyle { get; internal set; }

        /// <summary>
        /// Whether the font uses strikethrough.
        /// </summary>
        public bool Strikethrough { get; internal set; }

        /// <summary>
        /// Native Excel run baseline, when specified.
        /// </summary>
        public ExcelVerticalTextAlignment? VerticalTextAlignment { get; internal set; }

        /// <summary>
        /// Resolved font family name, when available.
        /// </summary>
        public string? FontName { get; internal set; }

        /// <summary>
        /// Whether the font family comes from a non-default cell font or a conditional-format override.
        /// </summary>
        public bool IsFontFamilyExplicit { get; internal set; }

        /// <summary>
        /// Whether the font colour replaces the one a table style gives the cell. Excel lets the table style win
        /// as long as the cell's font has the same colour setting as the workbook's default font.
        /// </summary>
        internal bool OverridesTableFontColor { get; set; }

        /// <summary>Whether the cell's font or a conditional format says the text is not bold, which a table style's bold can't undo.</summary>
        internal bool IsExplicitlyNotBold { get; set; }

        /// <summary>
        /// Physical font size, when specified by the resolved style.
        /// </summary>
        public OfficeLength? FontSize { get; internal set; }

        /// <summary>
        /// Excel text rotation value from the resolved cell alignment, when specified.
        /// Values 0-90 rotate text upward, 91-180 rotate text downward, and 255 represents stacked vertical text.
        /// </summary>
        public int? TextRotation { get; internal set; }

        /// <summary>
        /// Font color in ARGB hexadecimal form, when directly resolvable.
        /// </summary>
        public string? FontColorArgb { get; internal set; }

        /// <summary>
        /// Fill color in ARGB hexadecimal form, when directly resolvable.
        /// </summary>
        public string? FillColorArgb { get; internal set; }

        /// <summary>
        /// Excel pattern fill type, when the resolved style uses a pattern fill.
        /// </summary>
        public string? FillPatternType { get; internal set; }

        /// <summary>
        /// Pattern foreground color in ARGB hexadecimal form, when directly resolvable.
        /// </summary>
        public string? FillPatternForegroundColorArgb { get; internal set; }

        /// <summary>
        /// Pattern background color in ARGB hexadecimal form, when directly resolvable.
        /// </summary>
        public string? FillPatternBackgroundColorArgb { get; internal set; }

        /// <summary>
        /// Whether the resolved style uses a gradient fill that image export cannot render exactly yet.
        /// </summary>
        public bool FillGradientUnsupported { get; internal set; }

        /// <summary>
        /// First simple gradient fill stop color in ARGB hexadecimal form, when directly resolvable.
        /// </summary>
        public string? FillGradientStartColorArgb { get; internal set; }

        /// <summary>
        /// Last simple gradient fill stop color in ARGB hexadecimal form, when directly resolvable.
        /// </summary>
        public string? FillGradientEndColorArgb { get; internal set; }

        /// <summary>
        /// Linear gradient fill stops in offset order, when directly resolvable.
        /// </summary>
        public IReadOnlyList<ExcelGradientFillStopInspectionInfo> FillGradientStops { get; internal set; } = Array.Empty<ExcelGradientFillStopInspectionInfo>();

        /// <summary>
        /// Simple linear gradient angle in degrees, when directly resolvable.
        /// </summary>
        public double? FillGradientDegree { get; internal set; }

        /// <summary>
        /// Font color in RRGGBB hexadecimal form, when directly resolvable.
        /// </summary>
        public string? FontColorHex => ToRgbHex(FontColorArgb);

        /// <summary>
        /// Fill color in RRGGBB hexadecimal form, when directly resolvable.
        /// </summary>
        public string? FillColorHex => ToRgbHex(FillColorArgb);

        /// <summary>
        /// Whether the snapshot carries simple visual styling that can be mapped into PDF table output.
        /// </summary>
        public bool HasPdfVisualStyle =>
            Bold ||
            Italic ||
            Underline ||
            Strikethrough ||
            VerticalTextAlignment.HasValue ||
            FontColorArgb != null ||
            FillColorArgb != null ||
            FillPatternType != null ||
            FillPatternForegroundColorArgb != null ||
            FillPatternBackgroundColorArgb != null ||
            FillGradientUnsupported ||
            FillGradientStartColorArgb != null ||
            FillGradientEndColorArgb != null ||
            FillGradientStops.Count > 0 ||
            FillGradientDegree.HasValue ||
            FontSize.HasValue ||
            NumberFormatId != 0U ||
            NumberFormatCode != null ||
            Border != null ||
            HorizontalAlignment != null ||
            VerticalAlignment != null ||
            TextRotation.HasValue ||
            TextIndent.HasValue ||
            ShrinkToFit;

        /// <summary>
        /// Border metadata resolved for the cell style, when available.
        /// </summary>
        public ExcelCellBorderInfo? Border { get; internal set; }

        /// <summary>
        /// Horizontal alignment value, when specified.
        /// </summary>
        public string? HorizontalAlignment { get; internal set; }

        /// <summary>
        /// Vertical alignment value, when specified.
        /// </summary>
        public string? VerticalAlignment { get; internal set; }

        /// <summary>
        /// Indentation level from the resolved cell alignment, when specified.
        /// </summary>
        public uint? TextIndent { get; internal set; }

        /// <summary>
        /// Whether the cell is locked while the worksheet is protected. Cells are locked unless their style unlocks them.
        /// </summary>
        public bool Locked { get; internal set; } = true;

        /// <summary>
        /// Whether the cell formula is hidden from the formula bar while the worksheet is protected.
        /// </summary>
        public bool FormulaHidden { get; internal set; }

        /// <summary>
        /// Whether wrap text is enabled.
        /// </summary>
        public bool WrapText { get; internal set; }

        /// <summary>
        /// Whether text should shrink horizontally to fit the rendered cell.
        /// </summary>
        public bool ShrinkToFit { get; internal set; }

        private static string? ToRgbHex(string? argb) {
            if (string.IsNullOrWhiteSpace(argb)) {
                return null;
            }

            string value = argb!.Trim();
            return value.Length == 8 ? value.Substring(2) : value.Length == 6 ? value : null;
        }
    }

    /// <summary>
    /// Resolved Excel linear gradient stop metadata.
    /// </summary>
    public sealed class ExcelGradientFillStopInspectionInfo {
        internal ExcelGradientFillStopInspectionInfo(double offset, string colorArgb) {
            Offset = offset;
            ColorArgb = colorArgb;
        }

        /// <summary>Gradient stop offset between 0 and 1.</summary>
        public double Offset { get; }

        /// <summary>Gradient stop color in ARGB hexadecimal form.</summary>
        public string ColorArgb { get; }
    }

    /// <summary>
    /// Immutable border metadata resolved for a cell style.
    /// </summary>
    public sealed class ExcelCellBorderInfo {
        /// <summary>
        /// Creates border metadata that can be used when authoring a conditional-formatting differential style.
        /// </summary>
        /// <param name="left">Left border side.</param>
        /// <param name="right">Right border side.</param>
        /// <param name="top">Top border side.</param>
        /// <param name="bottom">Bottom border side.</param>
        /// <param name="diagonal">Diagonal border side.</param>
        /// <param name="diagonalUp">Whether the diagonal runs from bottom-left to top-right.</param>
        /// <param name="diagonalDown">Whether the diagonal runs from top-left to bottom-right.</param>
        public ExcelCellBorderInfo(
            ExcelBorderSideInfo? left = null,
            ExcelBorderSideInfo? right = null,
            ExcelBorderSideInfo? top = null,
            ExcelBorderSideInfo? bottom = null,
            ExcelBorderSideInfo? diagonal = null,
            bool diagonalUp = false,
            bool diagonalDown = false) {
            Left = left;
            Right = right;
            Top = top;
            Bottom = bottom;
            Diagonal = diagonal;
            DiagonalUp = diagonalUp;
            DiagonalDown = diagonalDown;
        }

        /// <summary>
        /// Left border side.
        /// </summary>
        public ExcelBorderSideInfo? Left { get; internal set; }

        /// <summary>
        /// Right border side.
        /// </summary>
        public ExcelBorderSideInfo? Right { get; internal set; }

        /// <summary>
        /// Top border side.
        /// </summary>
        public ExcelBorderSideInfo? Top { get; internal set; }

        /// <summary>
        /// Bottom border side.
        /// </summary>
        public ExcelBorderSideInfo? Bottom { get; internal set; }

        /// <summary>
        /// Diagonal border side.
        /// </summary>
        public ExcelBorderSideInfo? Diagonal { get; internal set; }

        /// <summary>
        /// Whether the diagonal border runs from bottom-left to top-right.
        /// </summary>
        public bool DiagonalUp { get; internal set; }

        /// <summary>
        /// Whether the diagonal border runs from top-left to bottom-right.
        /// </summary>
        public bool DiagonalDown { get; internal set; }
    }

    /// <summary>
    /// Immutable single-border-side metadata resolved from an OpenXML border definition.
    /// </summary>
    public sealed class ExcelBorderSideInfo {
        internal ExcelBorderSideInfo() { }

        /// <summary>
        /// Creates border-side metadata that can be used when authoring a conditional-formatting differential style.
        /// </summary>
        /// <param name="style">SpreadsheetML border style name.</param>
        /// <param name="colorArgb">Optional border color in ARGB hexadecimal form.</param>
        public ExcelBorderSideInfo(string style, string? colorArgb = null) {
            Style = style;
            ColorArgb = colorArgb;
        }

        /// <summary>
        /// Border style name as stored in the workbook.
        /// </summary>
        public string? Style { get; internal set; }

        /// <summary>
        /// Border color in ARGB hexadecimal form, when directly resolvable.
        /// </summary>
        public string? ColorArgb { get; internal set; }
    }

    /// <summary>
    /// Immutable hyperlink metadata resolved for a cell.
    /// </summary>
    public sealed class ExcelHyperlinkInfo {
        /// <summary>
        /// Whether the hyperlink targets an external address.
        /// </summary>
        public bool IsExternal { get; internal set; }

        /// <summary>
        /// Target URI or workbook location.
        /// </summary>
        public string Target { get; internal set; } = string.Empty;

        /// <summary>
        /// Optional hyperlink ScreenTip text.
        /// </summary>
        public string? Tooltip { get; internal set; }
    }
}
