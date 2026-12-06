using PdfCore = OfficeIMO.Pdf;
using DrawingCore = OfficeIMO.Drawing;

namespace OfficeIMO.Excel.Pdf {
    /// <summary>
    /// Options controlling first-party OfficeIMO Excel-to-PDF export.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelPdfExportOptions {
        /// <summary>Blocks output when conversion reports fidelity loss.</summary>
        public bool FailOnLoss { get; set; }

        private global::OfficeIMO.OfficeChartRenderOptions _chartRendering = new global::OfficeIMO.OfficeChartRenderOptions();

        /// <summary>How native charts are drawn, including what happens to formatting the chart renderer cannot reproduce exactly.</summary>
        public global::OfficeIMO.OfficeChartRenderOptions ChartRendering {
            get => _chartRendering;
            set => _chartRendering = value ?? throw new ArgumentNullException(nameof(value));
        }

        internal CancellationToken CancellationToken { get; set; }

        // A composed converter can provide layout data that has no XLSX representation.
        internal Func<string, int, int, (double Left, double Top, double Right, double Bottom)?>? WorksheetCellInsets { get; set; }
        internal IReadOnlyList<WorksheetCanvasGroup>? WorksheetCanvasGroups { get; set; }

        private int _headerRowCount = 1;
        private bool _headerRowCountSpecified;
        private int? _maxRowsPerSheet;
        private long _maxMaterializedWorksheetCells = 1_000_000;
        private PdfCore.PdfCreateOptions? _pdfOptions;
        private bool _pdfOptionsCreatedByRenderingProfile;
        private long? _fontlessRenderingProfileFontConfigurationState;
        private long? _fontlessRenderingProfileFontAssignmentVersion;
        private long? _renderingProfileOwnedFontConfigurationState;
        private long? _renderingProfileOwnedFontAssignmentVersion;
        private PdfCore.PdfResourcePolicy _resourcePolicy = PdfCore.PdfResourcePolicy.CreateDefault();
        private long? _renderingProfilePageSizeConfigurationState;

        /// <summary>
        /// Warnings populated when workbook content cannot be mapped faithfully.
        /// The collection is cleared at the start of each export.
        /// </summary>
        internal List<ExcelPdfExportWarning> Warnings { get; private set; } = new List<ExcelPdfExportWarning>();

        /// <summary>
        /// Shared conversion report populated alongside <see cref="Warnings"/> for wrapper-friendly diagnostics.
        /// The report is cleared at the start of each export.
        /// </summary>
        internal PdfCore.PdfConversionReport Report { get; private set; } = new PdfCore.PdfConversionReport();

        /// <summary>Workbook body font used for unformatted header and footer text during one export.</summary>
        internal string? RunningLineFontFamily { get; set; }

        /// <summary>Workbook body font size used for unformatted header and footer text during one export.</summary>
        internal double? RunningLineFontSize { get; set; }

        /// <summary>
        /// PDF creation options passed to the first-party PDF engine. The options are cloned before export.
        /// </summary>
        public PdfCore.PdfCreateOptions? PdfOptions {
            get => _pdfOptions;
            set {
                _pdfOptions = value;
                _pdfOptionsCreatedByRenderingProfile = false;
                _fontlessRenderingProfileFontConfigurationState = null;
                _fontlessRenderingProfileFontAssignmentVersion = null;
                _renderingProfileOwnedFontConfigurationState = null;
                _renderingProfileOwnedFontAssignmentVersion = null;
                _renderingProfilePageSizeConfigurationState = null;
            }
        }

        internal bool HasExplicitPdfFontConfiguration =>
            _pdfOptions != null
            && (!_fontlessRenderingProfileFontConfigurationState.HasValue
                || _pdfOptions.FontConfigurationState
                    != _fontlessRenderingProfileFontConfigurationState.Value
                || !_fontlessRenderingProfileFontAssignmentVersion.HasValue
                || _pdfOptions.FontConfigurationAssignmentVersion
                    != _fontlessRenderingProfileFontAssignmentVersion.Value);

        internal bool HasExplicitPdfPageSizeConfiguration =>
            _pdfOptions != null
            && (!_renderingProfilePageSizeConfigurationState.HasValue
                || _pdfOptions.PageSizeConfigurationState
                    != _renderingProfilePageSizeConfigurationState.Value);

        /// <summary>
        /// Optional workbook default font family used by the first-party PDF engine.
        /// </summary>
        public string? FontFamily { get; set; }

        /// <summary>Host-resource policy. Defaults to balanced conversion: system fonts and bounded in-source resources are allowed, while local and remote reads are denied.</summary>
        public PdfCore.PdfResourcePolicy ResourcePolicy {
            get => _resourcePolicy;
            set => _resourcePolicy = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>
        /// Built-in generated-text fallback groups applied by the Excel PDF converter.
        /// </summary>
        public PdfCore.PdfTextFallbackFeatures TextFallbacks { get; set; } = PdfCore.PdfTextFallbackFeatures.Default;

        /// <summary>
        /// Optional first-party page size in PDF points.
        /// </summary>
        public PdfCore.PdfPageSize? PageSize { get; set; }

        /// <summary>
        /// Optional first-party page margins in PDF points.
        /// </summary>
        public PdfCore.PdfPageMargins? Margins { get; set; }

        /// <summary>
        /// Controls whether sheets preserve worksheet coordinates or are reflowed as report tables.
        /// Defaults to <see cref="ExcelPdfWorksheetLayoutMode.WorksheetCanvas"/>.
        /// </summary>
        public ExcelPdfWorksheetLayoutMode WorksheetLayout { get; set; } = ExcelPdfWorksheetLayoutMode.WorksheetCanvas;

        /// <summary>
        /// Optional worksheet names, wildcard patterns, one-based positions or live worksheet identities.
        /// Null exports all worksheets in workbook order; an explicit empty or unmatched selection is rejected.
        /// </summary>
        public IReadOnlyList<OfficeSheetSelector>? Sheets { get; set; }

        /// <summary>
        /// When true, hidden workbook worksheets are omitted from the default all-sheets export. Explicit Sheets still export requested sheets. Defaults to true.
        /// </summary>
        public bool RespectWorkbookSheetVisibility { get; set; } = true;

        /// <summary>
        /// When true, worksheet print areas are used instead of the used range when configured. Defaults to true.
        /// </summary>
        public bool UseWorksheetPrintAreas { get; set; } = true;

        /// <summary>
        /// When true, worksheet orientation and margins are applied when explicit PDF options do not replace them. Defaults to true.
        /// </summary>
        public bool UseWorksheetPageSetup { get; set; } = true;

        /// <summary>
        /// When true, worksheet repeated print-title rows are exported as PDF table header rows. Defaults to true.
        /// </summary>
        public bool UseWorksheetPrintTitleRows { get; set; } = true;

        /// <summary>
        /// Repeats the worksheet's print-title columns on horizontal pages, including
        /// title columns outside the selected print area. Defaults to true.
        /// </summary>
        public bool UseWorksheetPrintTitleColumns { get; set; } = true;

        /// <summary>
        /// When true, manual worksheet row page breaks split the exported PDF table across pages. Defaults to true.
        /// </summary>
        public bool UseWorksheetPageBreaks { get; set; } = true;

        /// <summary>
        /// When true, simple worksheet header/footer text zones are exported to PDF page header/footer zones. Defaults to true.
        /// </summary>
        public bool UseWorksheetHeadersAndFooters { get; set; } = true;

        /// <summary>
        /// Optional local date/time provider used when expanding Excel header/footer &amp;D and &amp;T fields.
        /// </summary>
        public Func<DateTime>? HeaderFooterDateTimeProvider { get; set; }

        /// <summary>
        /// When true, supported worksheet header/footer images are exported to PDF header/footer image zones. Defaults to true.
        /// </summary>
        public bool UseWorksheetHeaderFooterImages { get; set; } = true;

        /// <summary>
        /// When true, simple worksheet cell number formats, font emphasis, colors, alignment, and borders are exported to PDF table cells. Defaults to true.
        /// </summary>
        public bool UseWorksheetCellStyles { get; set; } = true;

        /// <summary>
        /// When true, external worksheet cell hyperlinks and internal workbook links to exported sheets are exported as PDF table-cell link annotations. Defaults to true.
        /// </summary>
        public bool UseWorksheetHyperlinks { get; set; } = true;

        /// <summary>
        /// When true, supported worksheet pictures, shapes, and text boxes are exported at worksheet
        /// coordinates in canvas mode. Flow mode exports pictures and reports omitted shapes. Defaults to true.
        /// </summary>
        public bool UseWorksheetImages { get; set; } = true;

        /// <summary>
        /// When true, supported worksheet charts are exported as first-party PDF drawing snapshots. Defaults to true.
        /// </summary>
        public bool UseWorksheetCharts { get; set; } = true;

        /// <summary>
        /// Optional shared chart style applied to exported worksheet chart snapshots and generated chart legend tables.
        /// </summary>
        public DrawingCore.OfficeChartStyle? ChartStyle { get; set; }

        /// <summary>
        /// Optional shared chart layout applied to exported worksheet chart snapshots.
        /// </summary>
        public DrawingCore.OfficeChartLayout? ChartLayout { get; set; }

        /// <summary>
        /// When true, worksheet merged cells are exported as PDF table column and row spans. Defaults to true.
        /// </summary>
        public bool UseWorksheetMergedCells { get; set; } = true;

        /// <summary>
        /// When true, explicit worksheet column widths influence PDF table column proportions. Defaults to true.
        /// </summary>
        public bool UseWorksheetColumnWidths { get; set; } = true;

        /// <summary>
        /// When true, explicit worksheet row heights influence PDF table row heights. Defaults to true.
        /// </summary>
        public bool UseWorksheetRowHeights { get; set; } = true;

        /// <summary>
        /// When true, hidden worksheet rows and columns are omitted from the exported PDF table. Defaults to true.
        /// </summary>
        public bool RespectWorksheetHiddenRowsAndColumns { get; set; } = true;

        /// <summary>
        /// Determines whether exported sheets start with a generated worksheet-name heading. Defaults to false.
        /// </summary>
        public bool IncludeSheetHeadings { get; set; }

        /// <summary>
        /// Number of leading worksheet rows styled as table headers. Defaults to one row.
        /// </summary>
        public int HeaderRowCount {
            get => _headerRowCount;
            set {
                if (value < 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "Header row count cannot be negative.");
                }

                _headerRowCount = value;
                _headerRowCountSpecified = true;
            }
        }

        /// <summary>True when the caller set <see cref="HeaderRowCount"/> instead of keeping the default.</summary>
        internal bool HeaderRowCountSpecified => _headerRowCountSpecified;

        /// <summary>
        /// Optional maximum number of used-range rows exported from each sheet.
        /// </summary>
        public int? MaxRowsPerSheet {
            get => _maxRowsPerSheet;
            set {
                if (value.HasValue && value.Value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "Maximum exported row count must be positive.");
                }

                _maxRowsPerSheet = value;
            }
        }

        /// <summary>
        /// Maximum dense worksheet positions retained across all export ranges, including empty cells.
        /// Defaults to 1,000,000. Raise this only for trusted workbooks with sufficient memory.
        /// </summary>
        public long MaxMaterializedWorksheetCells {
            get => _maxMaterializedWorksheetCells;
            set => _maxMaterializedWorksheetCells = value > 0
                ? value : throw new ArgumentOutOfRangeException(nameof(value));
        }

        /// <summary>
        /// When true together with <see cref="MaxRowsPerSheet"/>, worksheet values and direct cell styles are read
        /// only through the bounded worksheet range. Metadata stored after the worksheet cell stream, such as
        /// print settings, merges, hyperlinks, and drawing anchors, is not materialized. Defaults to false.
        /// </summary>
        public bool UseBoundedWorksheetRead { get; set; }

        /// <summary>
        /// Text used for empty worksheet cells in the exported PDF table. Defaults to an empty string.
        /// </summary>
        public string EmptyCellText { get; set; } = string.Empty;

        /// <summary>
        /// How the conversion report describes clipped worksheet cells. <see cref="ExcelPdfDiagnosticsDetail.Summary"/>,
        /// the default, reports <c>table-cell-content-clipped</c>, <c>table-cell-paint-clipped</c> and
        /// <c>table-cell-canvas-clip-paint-clipped</c> once per code per contiguous range of a sheet, with its cell count
        /// and sample cells. Other codes, such as <c>table-cell-object-page-bounds-clipped</c>, are reported per occurrence.
        /// <see cref="ExcelPdfDiagnosticsDetail.PerCell"/> reports every occurrence separately, as earlier versions did;
        /// a merged cell can produce more than one.
        /// </summary>
        public ExcelPdfDiagnosticsDetail DiagnosticsDetail { get; set; } = ExcelPdfDiagnosticsDetail.Summary;

        /// <summary>
        /// Applies shared deterministic typography resources to the first-party PDF engine.
        /// Worksheet selection and page layout remain owned by this converter.
        /// </summary>
        [PowerForge.Fluent.FluentMutator("RenderingProfile")]
        internal ExcelPdfExportOptions UseRenderingProfile(
            DrawingCore.OfficeRenderingProfile profile,
            DrawingCore.OfficeRenderingProfileApplyMode mode = DrawingCore.OfficeRenderingProfileApplyMode.Replace) {
            ArgumentNullException.ThrowIfNull(profile);
            if (mode != DrawingCore.OfficeRenderingProfileApplyMode.Replace
                && mode != DrawingCore.OfficeRenderingProfileApplyMode.Overlay) {
                throw new ArgumentOutOfRangeException(nameof(mode));
            }

            bool createdPdfOptions = _pdfOptions == null;
            bool profileOwnsCurrentFontConfiguration =
                _pdfOptions != null
                && _renderingProfileOwnedFontConfigurationState.HasValue
                && _pdfOptions.FontConfigurationState
                    == _renderingProfileOwnedFontConfigurationState.Value
                && _renderingProfileOwnedFontAssignmentVersion.HasValue
                && _pdfOptions.FontConfigurationAssignmentVersion
                    == _renderingProfileOwnedFontAssignmentVersion.Value;
            bool profileOwnsCurrentPageSize =
                createdPdfOptions
                || (_pdfOptions != null
                    && _renderingProfilePageSizeConfigurationState.HasValue
                    && _pdfOptions.PageSizeConfigurationState
                        == _renderingProfilePageSizeConfigurationState.Value);
            PdfCore.PdfCreateOptions target = _pdfOptions ?? PdfCore.PdfCreateOptions.CreateNeutralOptions();
            target.UseRenderingProfile(profile, mode);
            if (createdPdfOptions) {
                _pdfOptions = target;
                _pdfOptionsCreatedByRenderingProfile = true;
            }
            if (profileOwnsCurrentPageSize) {
                _renderingProfilePageSizeConfigurationState =
                    target.PageSizeConfigurationState;
            } else {
                _renderingProfilePageSizeConfigurationState = null;
            }
            if (profile.Fonts.Faces.Count > 0) {
                _fontlessRenderingProfileFontConfigurationState = null;
                _fontlessRenderingProfileFontAssignmentVersion = null;
            } else if (_pdfOptionsCreatedByRenderingProfile
                && (createdPdfOptions
                    || (profileOwnsCurrentFontConfiguration
                        && (mode == DrawingCore.OfficeRenderingProfileApplyMode.Replace
                            || _fontlessRenderingProfileFontConfigurationState.HasValue)))) {
                _fontlessRenderingProfileFontConfigurationState =
                    target.FontConfigurationState;
                _fontlessRenderingProfileFontAssignmentVersion =
                    target.FontConfigurationAssignmentVersion;
            } else {
                _fontlessRenderingProfileFontConfigurationState = null;
                _fontlessRenderingProfileFontAssignmentVersion = null;
            }
            _renderingProfileOwnedFontConfigurationState =
                _pdfOptionsCreatedByRenderingProfile
                && (createdPdfOptions || profileOwnsCurrentFontConfiguration)
                    ? target.FontConfigurationState
                    : null;
            _renderingProfileOwnedFontAssignmentVersion =
                _renderingProfileOwnedFontConfigurationState.HasValue
                    ? target.FontConfigurationAssignmentVersion
                    : null;
            return this;
        }

        /// <summary>
        /// Applies a high-level export profile by setting the Excel PDF options that correspond to that profile.
        /// </summary>
        [PowerForge.Fluent.FluentMutator("Profile")]
        internal ExcelPdfExportOptions UseProfile(PdfCore.PdfExportProfile profile) {
            switch (profile) {
                case PdfCore.PdfExportProfile.Faithful:
                    WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas;
                    RespectWorkbookSheetVisibility = true;
                    UseWorksheetPrintAreas = true;
                    UseWorksheetPageSetup = true;
                    UseWorksheetPrintTitleRows = true;
                    UseWorksheetPrintTitleColumns = true;
                    UseWorksheetPageBreaks = true;
                    UseWorksheetHeadersAndFooters = true;
                    UseWorksheetHeaderFooterImages = true;
                    UseWorksheetCellStyles = true;
                    UseWorksheetHyperlinks = true;
                    UseWorksheetImages = true;
                    UseWorksheetCharts = true;
                    UseWorksheetMergedCells = true;
                    UseWorksheetColumnWidths = true;
                    UseWorksheetRowHeights = true;
                    RespectWorksheetHiddenRowsAndColumns = true;
                    IncludeSheetHeadings = false;
                    break;
                case PdfCore.PdfExportProfile.Lightweight:
                    WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable;
                    RespectWorkbookSheetVisibility = true;
                    UseWorksheetPrintAreas = true;
                    UseWorksheetPageSetup = true;
                    UseWorksheetPrintTitleRows = true;
                    UseWorksheetPrintTitleColumns = true;
                    UseWorksheetPageBreaks = true;
                    UseWorksheetHeadersAndFooters = true;
                    UseWorksheetHeaderFooterImages = false;
                    UseWorksheetCellStyles = true;
                    UseWorksheetHyperlinks = false;
                    UseWorksheetImages = false;
                    UseWorksheetCharts = false;
                    UseWorksheetMergedCells = true;
                    UseWorksheetColumnWidths = true;
                    UseWorksheetRowHeights = true;
                    RespectWorksheetHiddenRowsAndColumns = true;
                    IncludeSheetHeadings = false;
                    break;
                case PdfCore.PdfExportProfile.PrintReady:
                    WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas;
                    RespectWorkbookSheetVisibility = true;
                    UseWorksheetPrintAreas = true;
                    UseWorksheetPageSetup = true;
                    UseWorksheetPrintTitleRows = true;
                    UseWorksheetPrintTitleColumns = true;
                    UseWorksheetPageBreaks = true;
                    UseWorksheetHeadersAndFooters = true;
                    UseWorksheetHeaderFooterImages = true;
                    UseWorksheetCellStyles = true;
                    UseWorksheetHyperlinks = true;
                    UseWorksheetImages = true;
                    UseWorksheetCharts = true;
                    UseWorksheetMergedCells = true;
                    UseWorksheetColumnWidths = true;
                    UseWorksheetRowHeights = true;
                    RespectWorksheetHiddenRowsAndColumns = true;
                    IncludeSheetHeadings = false;
                    break;
                case PdfCore.PdfExportProfile.TextOnly:
                    WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable;
                    RespectWorkbookSheetVisibility = true;
                    UseWorksheetPrintAreas = true;
                    UseWorksheetPageSetup = true;
                    UseWorksheetPrintTitleRows = true;
                    UseWorksheetPrintTitleColumns = true;
                    UseWorksheetPageBreaks = true;
                    UseWorksheetHeadersAndFooters = true;
                    UseWorksheetHeaderFooterImages = false;
                    UseWorksheetCellStyles = false;
                    UseWorksheetHyperlinks = false;
                    UseWorksheetImages = false;
                    UseWorksheetCharts = false;
                    UseWorksheetMergedCells = true;
                    UseWorksheetColumnWidths = true;
                    UseWorksheetRowHeights = true;
                    RespectWorksheetHiddenRowsAndColumns = true;
                    IncludeSheetHeadings = false;
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unsupported PDF export profile.");
            }

            return this;
        }

        /// <summary>Creates an independent copy of renderer settings, including PDF options.</summary>
        public ExcelPdfExportOptions Clone() {
            var copy = CloneForConversion();
            copy._pdfOptions = PdfOptions?.Clone();
            return copy;
        }

        internal ExcelPdfExportOptions CloneForConversion() {
            var clone = (ExcelPdfExportOptions)MemberwiseClone();
            clone._chartRendering = ChartRendering.Clone();
            clone._pdfOptions = PdfOptions?.CreateDocumentSnapshot(useThemeDefaults: false);
            clone.Sheets = Sheets?.ToArray();
            clone.ResourcePolicy = ResourcePolicy.Clone();
            clone.Warnings = new List<ExcelPdfExportWarning>();
            clone.Report = new PdfCore.PdfConversionReport();
            return clone;
        }
    }
}
