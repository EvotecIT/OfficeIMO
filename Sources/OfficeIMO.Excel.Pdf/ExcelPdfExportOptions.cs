using PdfCore = OfficeIMO.Pdf;
using DrawingCore = OfficeIMO.Drawing;

namespace OfficeIMO.Excel.Pdf {
    /// <summary>
    /// Options controlling first-party OfficeIMO Excel-to-PDF export.
    /// </summary>
    /// <remarks>
    /// PDF writer settings, including the body font, the host-resource policy, text fallbacks, document metadata and the
    /// page theme, live on <see cref="PdfOptions"/>. <see cref="OfficeOutputOptions.LossPolicy"/> is the only loss switch
    /// and <see cref="OfficeOutputOptions.MaxOutputBytes"/> the only output byte limit.
    /// <see cref="OfficeOutputOptions.Culture"/> formats cell values, chart labels and the date and time of header and
    /// footer fields. Null keeps cells and charts invariant and header and footer fields in the current culture. A locale
    /// in a cell's own number format, such as <c>[$-407]</c>, still picks its month and day names. Excel to PDF reports no progress, so <see cref="OfficeOutputOptions.Progress"/>
    /// must stay null.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelPdfExportOptions : OfficeOutputOptions {
        private global::OfficeIMO.OfficeChartRenderOptions _chartRendering = new global::OfficeIMO.OfficeChartRenderOptions();

        /// <summary>How native charts are drawn, including what happens to formatting the chart renderer cannot reproduce exactly.</summary>
        public global::OfficeIMO.OfficeChartRenderOptions ChartRendering {
            get => _chartRendering;
            set => _chartRendering = value ?? throw new ArgumentNullException(nameof(value));
        }

        internal CancellationToken CancellationToken { get; set; }

        /// <summary>Set for a conversion that writes the PDF once and drops its model, so pages need not be kept for later edits.</summary>
        internal bool SavesModelOnce { get; set; }

        // A composed converter can provide layout data that has no XLSX representation.
        internal Func<string, int, int, (double Left, double Top, double Right, double Bottom)?>? WorksheetCellInsets { get; set; }
        internal IReadOnlyList<WorksheetCanvasGroup>? WorksheetCanvasGroups { get; set; }

        /// <summary>Default for <see cref="MaxMaterializedWorksheetCells"/> (5,000,000).</summary>
        public static long DefaultMaxMaterializedWorksheetCells => 5_000_000;

        private PdfCore.PdfCreateOptions _pdfOptions = new PdfCore.PdfCreateOptions();
        private bool _pdfOptionsCreatedByRenderingProfile;
        // The caller assigned PdfOptions: like a caller-built PDF configuration, it counts as an explicit font choice.
        private bool _pdfOptionsAssignedByCaller;
        private long? _fontlessRenderingProfileFontConfigurationState;
        private long? _fontlessRenderingProfileFontAssignmentVersion;
        private long? _renderingProfileOwnedFontConfigurationState;
        private long? _renderingProfileOwnedFontAssignmentVersion;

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

        /// <summary>The name of the workbook body font, whether or not it can be read.</summary>
        internal string? WorkbookFontFamily { get; set; }

        /// <summary>Workbook body font size used for unformatted header and footer text during one export.</summary>
        internal double? RunningLineFontSize { get; set; }

        /// <summary>
        /// PDF writer settings. <see cref="PdfCore.PdfCreateOptions.FontFamily"/> is the workbook body font used instead of
        /// the workbook's own; <see cref="PdfCore.PdfCreateOptions.ResourcePolicy"/> decides whether installed fonts may be
        /// embedded, so a policy that forbids them also turns <see cref="PdfCore.PdfCreateOptions.EmbedDefaultFonts"/> off for
        /// the conversion; <see cref="PdfCore.PdfCreateOptions.Properties"/> sets the document information. Page styling is
        /// neutral unless <see cref="PdfCore.PdfCreateOptions.Theme"/> is set. Set <see cref="OfficeOutputOptions.MaxOutputBytes"/>
        /// instead of <see cref="PdfCore.PdfCreateOptions.MaxGeneratedOutputBytes"/>. The options are copied before export.
        /// </summary>
        public PdfCore.PdfCreateOptions PdfOptions {
            get => _pdfOptions;
            set {
                _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
                _pdfOptionsAssignedByCaller = true;
                _pdfOptionsCreatedByRenderingProfile = false;
                _fontlessRenderingProfileFontConfigurationState = null;
                _fontlessRenderingProfileFontAssignmentVersion = null;
                _renderingProfileOwnedFontConfigurationState = null;
                _renderingProfileOwnedFontAssignmentVersion = null;
            }
        }

        // The default PDF settings select no font until the caller sets a body font, font files or a body size.
        internal bool HasExplicitPdfFontConfiguration =>
            (_pdfOptionsAssignedByCaller || _pdfOptionsCreatedByRenderingProfile || _pdfOptions.HasDocumentFontConfiguration
                || _pdfOptions.HasNamedFontFamilies || _pdfOptions.DefaultFontSizeAssignmentVersion != 0L)
            && (!_fontlessRenderingProfileFontConfigurationState.HasValue
                || _pdfOptions.FontConfigurationState
                    != _fontlessRenderingProfileFontConfigurationState.Value
                || !_fontlessRenderingProfileFontAssignmentVersion.HasValue
                || _pdfOptions.FontConfigurationAssignmentVersion
                    != _fontlessRenderingProfileFontAssignmentVersion.Value);

        // A rendering profile never sets the page size, so only the caller's own setting counts.
        internal bool HasExplicitPdfPageSizeConfiguration => _pdfOptions.HasExplicitPageSize;

        /// <summary>
        /// Optional first-party page size in PDF points.
        /// </summary>
        public global::OfficeIMO.OfficePageSize? PageSize { get; set; }

        /// <summary>
        /// Optional first-party page margins in PDF points.
        /// </summary>
        public global::OfficeIMO.OfficeInsets? Margins { get; set; }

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
        /// Worksheet settings and content the export carries over. Defaults to <see cref="ExcelPdfWorksheetFeatures.All"/>.
        /// </summary>
        public ExcelPdfWorksheetFeatures WorksheetFeatures { get; set; } = ExcelPdfWorksheetFeatures.All;

        internal bool Uses(ExcelPdfWorksheetFeatures feature) => (WorksheetFeatures & feature) == feature;

        /// <summary>
        /// Optional local date/time provider used when expanding Excel header/footer &amp;D and &amp;T fields.
        /// </summary>
        public Func<DateTime>? HeaderFooterDateTimeProvider { get; set; }

        /// <summary>
        /// Determines whether exported sheets start with a generated worksheet-name heading. Defaults to false.
        /// </summary>
        public bool IncludeSheetHeadings { get; set; }

        /// <summary>
        /// Number of leading worksheet rows styled as table headers. Null, the default, uses none on the worksheet canvas,
        /// which repeats only print-title rows as a spreadsheet does, and one row in flow layout. Must not be negative.
        /// </summary>
        public int? HeaderRowCount { get; set; }

        /// <summary>
        /// Optional maximum number of used-range rows exported from each sheet. Null exports every row. Must be positive.
        /// </summary>
        public int? MaxRowsPerSheet { get; set; }

        /// <summary>
        /// Maximum used worksheet cells across all export ranges. A bounded read counts every position as used.
        /// Defaults to <see cref="DefaultMaxMaterializedWorksheetCells"/>. By default the ranges can span 12,000,000 positions, used or empty
        /// (2,000,000 in the <see cref="ExcelPdfWorksheetLayoutMode.FlowTable"/> layout), and repeated print titles can add 1,000,000 cells to a sheet.
        /// With a limit you set, the ranges can span eight times as many positions, and repeated titles can fill the limit or double a range.
        /// Raise this only for trusted workbooks with sufficient memory.
        /// </summary>
        public long MaxMaterializedWorksheetCells {
            get => _maxMaterializedWorksheetCells ?? DefaultMaxMaterializedWorksheetCells;
            set => _maxMaterializedWorksheetCells = value;
        }

        private long? _maxMaterializedWorksheetCells;

        /// <summary>
        /// The most positions, used or empty, that the ranges of one export may span. An empty position holds no value but
        /// still takes room in the arrays of its range.
        /// </summary>
        internal long MaxWorksheetPositions => _maxMaterializedWorksheetCells is not { } limit
            ? WorksheetLayout == ExcelPdfWorksheetLayoutMode.FlowTable ? DefaultMaxFlowTablePositions : DefaultMaxWorksheetPositions
            : limit > long.MaxValue / PositionsPerUsedCell ? long.MaxValue : limit * PositionsPerUsedCell;

        private const int PositionsPerUsedCell = 8;
        // Each keeps a mostly empty range at about 2 GB of memory. A flow table lays out every empty cell.
        private const long DefaultMaxWorksheetPositions = 12_000_000;
        private const long DefaultMaxFlowTablePositions = 2_000_000;

        /// <summary>
        /// The most cells laid out across the pages of one print area. Repeated print titles can multiply a small sheet, so by
        /// default they may add only <paramref name="repeatedCells"/> to the area's own. With a limit set by the caller they may
        /// fill that limit or double the cells read, including rows that <see cref="MaxRowsPerSheet"/> leaves out.
        /// </summary>
        internal long GetMaxProjectedCells(long areaCells, long readCells, long repeatedCells) =>
            _maxMaterializedWorksheetCells is { } limit ? Math.Max(limit, 2L * readCells) : areaCells + repeatedCells;

        /// <summary>
        /// How much of each worksheet is read. Defaults to <see cref="ExcelPdfWorksheetRead.Full"/>;
        /// <see cref="ExcelPdfWorksheetRead.Bounded"/> requires <see cref="MaxRowsPerSheet"/>.
        /// </summary>
        public ExcelPdfWorksheetRead WorksheetRead { get; set; }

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

            // The default PDF settings count as created by the first profile while nothing has configured their fonts.
            bool createdPdfOptions = !_pdfOptionsCreatedByRenderingProfile && !_pdfOptionsAssignedByCaller
                && !_pdfOptions.HasDocumentFontConfiguration && !_pdfOptions.HasNamedFontFamilies;
            bool profileOwnsCurrentFontConfiguration =
                _renderingProfileOwnedFontConfigurationState.HasValue
                && _pdfOptions.FontConfigurationState
                    == _renderingProfileOwnedFontConfigurationState.Value
                && _renderingProfileOwnedFontAssignmentVersion.HasValue
                && _pdfOptions.FontConfigurationAssignmentVersion
                    == _renderingProfileOwnedFontAssignmentVersion.Value;
            PdfCore.PdfCreateOptions target = _pdfOptions;
            target.UseRenderingProfile(profile, mode);
            if (createdPdfOptions) {
                _pdfOptionsCreatedByRenderingProfile = true;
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
        internal ExcelPdfExportOptions UseProfile(OfficeConversionProfile profile) {
            const ExcelPdfWorksheetFeatures richContent = ExcelPdfWorksheetFeatures.HeaderFooterImages
                | ExcelPdfWorksheetFeatures.Hyperlinks | ExcelPdfWorksheetFeatures.Images | ExcelPdfWorksheetFeatures.Charts;
            switch (profile) {
                case OfficeConversionProfile.Faithful:
                case OfficeConversionProfile.PrintReady:
                    WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas;
                    WorksheetFeatures = ExcelPdfWorksheetFeatures.All;
                    break;
                case OfficeConversionProfile.Lightweight:
                    WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable;
                    WorksheetFeatures = ExcelPdfWorksheetFeatures.All & ~richContent;
                    break;
                case OfficeConversionProfile.TextOnly:
                    WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable;
                    WorksheetFeatures = ExcelPdfWorksheetFeatures.All & ~(richContent | ExcelPdfWorksheetFeatures.CellStyles);
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(profile), profile, "Unsupported PDF export profile.");
            }
            IncludeSheetHeadings = false;
            return this;
        }

        /// <summary>Creates an independent copy of these settings, including the PDF options. Never validates.</summary>
        public ExcelPdfExportOptions Clone() => (ExcelPdfExportOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            var clone = new ExcelPdfExportOptions {
                ChartRendering = ChartRendering.Clone(),
                WorksheetCellInsets = WorksheetCellInsets,
                WorksheetCanvasGroups = WorksheetCanvasGroups,
                PageSize = PageSize,
                Margins = Margins,
                WorksheetLayout = WorksheetLayout,
                Sheets = Sheets?.ToArray(),
                WorksheetFeatures = WorksheetFeatures,
                HeaderFooterDateTimeProvider = HeaderFooterDateTimeProvider,
                IncludeSheetHeadings = IncludeSheetHeadings,
                HeaderRowCount = HeaderRowCount,
                MaxRowsPerSheet = MaxRowsPerSheet,
                _maxMaterializedWorksheetCells = _maxMaterializedWorksheetCells,
                WorksheetRead = WorksheetRead,
                EmptyCellText = EmptyCellText,
                DiagnosticsDetail = DiagnosticsDetail
            };
            CopyOutputOptionsTo(clone);
            // The setter would forget what the rendering profile owns of the PDF settings, so the fields move directly.
            clone._pdfOptions = _pdfOptions.Clone();
            clone._pdfOptionsCreatedByRenderingProfile = _pdfOptionsCreatedByRenderingProfile;
            clone._pdfOptionsAssignedByCaller = _pdfOptionsAssignedByCaller;
            clone._fontlessRenderingProfileFontConfigurationState = _fontlessRenderingProfileFontConfigurationState;
            clone._fontlessRenderingProfileFontAssignmentVersion = _fontlessRenderingProfileFontAssignmentVersion;
            clone._renderingProfileOwnedFontConfigurationState = _renderingProfileOwnedFontConfigurationState;
            clone._renderingProfileOwnedFontAssignmentVersion = _renderingProfileOwnedFontAssignmentVersion;
            return clone;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            if (Progress != null) throw new ArgumentException("Excel to PDF reports no progress, so Progress must stay null.", nameof(Progress));
            if (!Enum.IsDefined(typeof(ExcelPdfWorksheetLayoutMode), WorksheetLayout)) throw new ArgumentOutOfRangeException(nameof(WorksheetLayout));
            if ((WorksheetFeatures & ~ExcelPdfWorksheetFeatures.All) != 0) throw new ArgumentOutOfRangeException(nameof(WorksheetFeatures));
            if (!Enum.IsDefined(typeof(ExcelPdfWorksheetRead), WorksheetRead)) throw new ArgumentOutOfRangeException(nameof(WorksheetRead));
            if (!Enum.IsDefined(typeof(ExcelPdfDiagnosticsDetail), DiagnosticsDetail)) throw new ArgumentOutOfRangeException(nameof(DiagnosticsDetail));
            if (HeaderRowCount < 0) throw new ArgumentOutOfRangeException(nameof(HeaderRowCount), "Header row count cannot be negative.");
            if (MaxRowsPerSheet <= 0) throw new ArgumentOutOfRangeException(nameof(MaxRowsPerSheet), "Maximum exported row count must be positive.");
            if (MaxMaterializedWorksheetCells < 1) throw new ArgumentOutOfRangeException(nameof(MaxMaterializedWorksheetCells), "The cell limit must be positive.");
            if (WorksheetRead == ExcelPdfWorksheetRead.Bounded && !MaxRowsPerSheet.HasValue) {
                throw new ArgumentException("A bounded worksheet read needs MaxRowsPerSheet.", nameof(WorksheetRead));
            }
            if (EmptyCellText == null) throw new ArgumentNullException(nameof(EmptyCellText));
            if (_pdfOptions.MaxGeneratedOutputBytes.HasValue) {
                throw new ArgumentException("Set MaxOutputBytes on ExcelPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
            }
        }

        /// <summary>
        /// The validated copy one conversion works on: the PDF settings become a conversion snapshot (neutral unless a
        /// theme is set) limited to <see cref="OfficeOutputOptions.MaxOutputBytes"/>, and per-call state starts empty.
        /// </summary>
        internal static ExcelPdfExportOptions CreateEffective(ExcelPdfExportOptions? options) {
            ExcelPdfExportOptions effective = (options ?? new ExcelPdfExportOptions()).Clone();
            effective.Validate();
            effective._pdfOptions = PdfCore.PdfCreateOptions.CreateConversionSnapshot(effective._pdfOptions);
            effective._pdfOptions.MaxGeneratedOutputBytes = effective.MaxOutputBytes;
            return effective;
        }
    }
}
