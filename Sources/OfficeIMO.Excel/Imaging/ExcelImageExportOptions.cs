using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Options for dependency-free Excel range, worksheet, and workbook image export.
    /// </summary>
    /// <remarks>
    /// <see cref="OfficeImageExportOptions.PageSelector"/> picks worksheets on a workbook export, by position or by name
    /// (<c>"Summary,Data"</c>, <c>"2-3"</c>, <c>"all,!Archive"</c>), and the images of one worksheet (print-area areas and
    /// page-break pages) on a worksheet batch export. Range exports and single-image worksheet exports reject it.
    /// <see cref="OfficeOutputOptions.Culture"/> formats cell values, chart labels and header and footer dates and times.
    /// Null keeps cells and charts invariant and header and footer fields in the current culture.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelImageExportOptions : OfficeImageExportOptions {
        /// <summary>Default for <see cref="MaxRenderedCells"/>.</summary>
        public static int DefaultMaxRenderedCells => 100_000;

        /// <summary>Default for <see cref="MaxTotalSourceImageBytes"/>.</summary>
        public static long DefaultMaxTotalSourceImageBytes => 256L * 1024L * 1024L;

        /// <summary>Default for <see cref="MaxPageBreakImages"/>.</summary>
        public static int DefaultMaxPageBreakImages => 1_000;

        /// <summary>Default for <see cref="Gridlines"/>: light gray (#D9D9D9).</summary>
        public static OfficeColor DefaultGridlineColor => OfficeColor.FromRgb(217, 217, 217);

        /// <summary>
        /// Colour of the default worksheet gridlines. Null draws no gridlines. Defaults to <see cref="DefaultGridlineColor"/>.
        /// </summary>
        public OfficeColor? Gridlines { get; set; } = DefaultGridlineColor;

        /// <summary>
        /// Which parts of the worksheet are drawn. Defaults to <see cref="ExcelImageExportContent.Default"/>: images, charts, drawing
        /// objects, conditional formatting and hyperlink hints, without comment bodies or the workbook path in headers and footers.
        /// </summary>
        public ExcelImageExportContent Content { get; set; } = ExcelImageExportContent.Default;

        /// <summary>
        /// Which hidden content is drawn. Defaults to <see cref="ExcelHiddenContent.None"/>. Worksheets picked by
        /// <see cref="OfficeImageExportOptions.PageSelector"/> render whether or not they are hidden.
        /// </summary>
        public ExcelHiddenContent HiddenContent { get; set; }

        /// <summary>
        /// Which part of each worksheet renders. Defaults to <see cref="ExcelImageExportScope.UsedRange"/>.
        /// <see cref="ExcelImageExportScope.Range"/> renders <see cref="Range"/>.
        /// </summary>
        public ExcelImageExportScope Scope { get; set; }

        /// <summary>A1 range rendered when <see cref="Scope"/> is <see cref="ExcelImageExportScope.Range"/>; must stay null otherwise.</summary>
        public string? Range { get; set; }

        /// <summary>
        /// Where a worksheet batch export splits the rendered area into separate images. Defaults to <see cref="ExcelImageExportPageBreaks.None"/>.
        /// Single-image worksheet exports render the unsplit area and report it; range exports reject a split.
        /// </summary>
        public ExcelImageExportPageBreaks PageBreaks { get; set; }

        /// <summary>
        /// Date used to evaluate relative conditional-formatting time-period rules such as Today, Yesterday, Last7Days, and ThisMonth.
        /// When omitted, image export uses the current local date captured once per export.
        /// </summary>
        public DateTime? ConditionalFormattingDate { get; set; }

        /// <summary>Timestamp for dynamic header/footer fields; captured once per export when omitted.</summary>
        public DateTime? HeaderFooterDateTime { get; set; }

        /// <summary>
        /// Width of the columns when neither they nor the worksheet store one: a default or base column width of the worksheet comes
        /// first. Until it is set, the image uses the width Excel gives such columns with the default font of the workbook, which is
        /// 64 pixels for Calibri 11, Aptos Narrow 11 and Arial 10. Columns are whole pixels wide, as in Excel, so a value is rounded.
        /// </summary>
        public OfficeLength DefaultColumnWidth {
            get => ColumnWidthOverride ?? OfficeLength.Pixels(64);
            set => ColumnWidthOverride = value;
        }

        /// <summary>
        /// Height of the rows without a stored height, in place of the default row height of the worksheet. Until it is set, the image
        /// uses that default, or the height Excel gives the workbook font, and makes rows with larger or wrapped text as tall as the text.
        /// </summary>
        public OfficeLength DefaultRowHeight {
            get => RowHeightOverride ?? OfficeLength.Pixels(20);
            set => RowHeightOverride = value;
        }

        /// <summary>The value set as <see cref="DefaultColumnWidth"/>, if any.</summary>
        internal OfficeLength? ColumnWidthOverride { get; private set; }

        /// <summary>The value set as <see cref="DefaultRowHeight"/>, if any.</summary>
        internal OfficeLength? RowHeightOverride { get; private set; }

        /// <summary>
        /// Maximum number of worksheet cells materialized for one visual snapshot.
        /// This limit is applied before rows, columns, and cells are expanded from drawing-driven ranges.
        /// </summary>
        public int MaxRenderedCells { get; set; } = DefaultMaxRenderedCells;

        /// <summary>
        /// Maximum aggregate bytes read from embedded worksheet images for one visual snapshot.
        /// This is independent from <see cref="OfficeOutputOptions.MaxOutputBytes"/>, which limits encoded output bytes.
        /// </summary>
        public long MaxTotalSourceImageBytes { get; set; } = DefaultMaxTotalSourceImageBytes;

        /// <summary>
        /// Maximum number of images that multi-area print ranges and page breaks may produce for one worksheet export.
        /// </summary>
        public int MaxPageBreakImages { get; set; } = DefaultMaxPageBreakImages;

        internal bool Includes(ExcelImageExportContent content) => (Content & content) == content;

        internal bool IncludesHidden(ExcelHiddenContent content) => (HiddenContent & content) == content;

        /// <summary>Creates an independent copy of these settings. Values are validated when an export uses them.</summary>
        public new ExcelImageExportOptions Clone() => (ExcelImageExportOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            ExcelImageExportOptions target = CopyImageExportOptionsTo(new ExcelImageExportOptions());
            target.Gridlines = Gridlines;
            target.Content = Content;
            target.HiddenContent = HiddenContent;
            target.Scope = Scope;
            target.Range = Range;
            target.PageBreaks = PageBreaks;
            target.ConditionalFormattingDate = ConditionalFormattingDate;
            target.HeaderFooterDateTime = HeaderFooterDateTime;
            target.ColumnWidthOverride = ColumnWidthOverride;
            target.RowHeightOverride = RowHeightOverride;
            target.MaxRenderedCells = MaxRenderedCells;
            target.MaxTotalSourceImageBytes = MaxTotalSourceImageBytes;
            target.MaxPageBreakImages = MaxPageBreakImages;
            return target;
        }

        /// <inheritdoc />
        internal override bool FormatsCultureValues => true;

        /// <inheritdoc />
        protected override void ValidateCore() {
            base.ValidateCore();
            const ExcelImageExportContent allContent = ExcelImageExportContent.Images | ExcelImageExportContent.Charts | ExcelImageExportContent.DrawingObjects |
                ExcelImageExportContent.ConditionalFormatting | ExcelImageExportContent.HyperlinkHints | ExcelImageExportContent.CommentBodies |
                ExcelImageExportContent.HeaderFooterWorkbookPath;
            if ((Content & ~allContent) != 0) throw new ArgumentOutOfRangeException(nameof(Content));
            if ((HiddenContent & ~ExcelHiddenContent.All) != 0) throw new ArgumentOutOfRangeException(nameof(HiddenContent));
            if (!Enum.IsDefined(typeof(ExcelImageExportScope), Scope)) throw new ArgumentOutOfRangeException(nameof(Scope));
            if (!Enum.IsDefined(typeof(ExcelImageExportPageBreaks), PageBreaks)) throw new ArgumentOutOfRangeException(nameof(PageBreaks));
            if (Scope == ExcelImageExportScope.Range) {
                if (string.IsNullOrWhiteSpace(Range) || !ExcelSheet.TryNormalizeWorksheetImageRange(Range!, out _)) {
                    throw new ArgumentException("Range must be a supported A1 cell or range reference when Scope is Range.", nameof(Range));
                }
            } else if (Range != null) {
                throw new ArgumentException("Range is read only when Scope is Range.", nameof(Range));
            }
            if (DefaultColumnWidth.ToEmus() <= 0) throw new ArgumentOutOfRangeException(nameof(DefaultColumnWidth), "The default column width must be positive.");
            if (DefaultRowHeight.ToEmus() <= 0) throw new ArgumentOutOfRangeException(nameof(DefaultRowHeight), "The default row height must be positive.");
            if (MaxRenderedCells < 1) throw new ArgumentOutOfRangeException(nameof(MaxRenderedCells), "The rendered-cell limit must be positive.");
            if (MaxTotalSourceImageBytes < 1L) throw new ArgumentOutOfRangeException(nameof(MaxTotalSourceImageBytes), "The source-image byte limit must be positive.");
            if (MaxPageBreakImages < 1) throw new ArgumentOutOfRangeException(nameof(MaxPageBreakImages), "The page-break image limit must be positive.");
        }

        /// <summary>Rejects a page selector on a call that renders one image.</summary>
        internal void RejectPageSelector(string call) {
            if (PageSelector != null) throw new ArgumentException(call + " renders one image, so PageSelector must stay null.", nameof(PageSelector));
        }

        /// <summary>Rejects the settings that pick or split worksheet content, for a range export that renders its own cells.</summary>
        internal void RejectWorksheetScope() {
            RejectPageSelector("A range export");
            if (Scope != ExcelImageExportScope.UsedRange) throw new ArgumentException("A range export renders its own cells, so Scope must stay UsedRange.", nameof(Scope));
            if (PageBreaks != ExcelImageExportPageBreaks.None) throw new ArgumentException("A range export renders one image, so PageBreaks must stay None.", nameof(PageBreaks));
        }
    }

    /// <summary>Parts of a worksheet drawn by Excel image export.</summary>
    [Flags]
    public enum ExcelImageExportContent {
        /// <summary>Cells only.</summary>
        None = 0,
        /// <summary>Embedded pictures.</summary>
        Images = 1,
        /// <summary>Charts the shared chart renderer supports.</summary>
        Charts = 2,
        /// <summary>Supported drawing objects, such as simple shapes and text boxes.</summary>
        DrawingObjects = 4,
        /// <summary>Supported conditional-formatting visuals: fills, data bars, colour scales and icons.</summary>
        ConditionalFormatting = 8,
        /// <summary>A blue underline on hyperlink cells whose style does not already show the link.</summary>
        HyperlinkHints = 16,
        /// <summary>Visible cell comment and threaded-comment bodies, drawn as callouts.</summary>
        CommentBodies = 32,
        /// <summary>
        /// The workbook folder in header and footer <c>&amp;Z</c> and <c>&amp;[Path]</c> fields. Off by default so exported
        /// images don't expose local or server paths.
        /// </summary>
        HeaderFooterWorkbookPath = 64,
        /// <summary>Images, charts, drawing objects, conditional formatting and hyperlink hints.</summary>
        Default = Images | Charts | DrawingObjects | ConditionalFormatting | HyperlinkHints
    }

    /// <summary>Hidden worksheet content drawn by Excel image export.</summary>
    [Flags]
    public enum ExcelHiddenContent {
        /// <summary>Hidden rows, columns and worksheets are skipped.</summary>
        None = 0,
        /// <summary>Hidden rows and columns, and the objects anchored in them.</summary>
        RowsAndColumns = 1,
        /// <summary>Hidden and very hidden worksheets on a workbook export without a page selector.</summary>
        Sheets = 2,
        /// <summary>All hidden content.</summary>
        All = RowsAndColumns | Sheets
    }

    /// <summary>Which part of a worksheet Excel image export renders.</summary>
    public enum ExcelImageExportScope {
        /// <summary>The used range, extended to the drawings, charts and pictures that are drawn.</summary>
        UsedRange = 0,
        /// <summary>The configured print area, one image per area on a batch export. Falls back to the used range, with a diagnostic, when there is none.</summary>
        PrintArea = 1,
        /// <summary>The A1 range in <see cref="ExcelImageExportOptions.Range"/>.</summary>
        Range = 2
    }

    /// <summary>Where a worksheet batch export splits the rendered area into separate images.</summary>
    public enum ExcelImageExportPageBreaks {
        /// <summary>No split.</summary>
        None = 0,
        /// <summary>At manual row and column page breaks, with print titles and headers and footers on each page.</summary>
        Manual = 1
    }
}
