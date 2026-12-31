using System.Globalization;

namespace OfficeIMO.Pdf.Excel {
    /// <summary>Column value kinds written as typed Excel cells instead of text.</summary>
    [Flags]
    public enum PdfExcelTypedColumns {
        /// <summary>Every value is written as text.</summary>
        None = 0,
        /// <summary>Numeric and currency columns become numeric cells when every non-empty value parses. In a column of
        /// numbers with a few words or dashes among them, only the numbers do.</summary>
        Numbers = 1,
        /// <summary>Columns of invariant true/false values become boolean cells.</summary>
        Booleans = 2,
        /// <summary>Unambiguous date, date-time and clock-time columns become date/time cells.</summary>
        DatesAndTimes = 4,
        /// <summary>Columns of percentages become fractional numeric cells.</summary>
        Percentages = 8,
        /// <summary>Every supported kind.</summary>
        All = Numbers | Booleans | DatesAndTimes | Percentages
    }

    /// <summary>Where the column names of an imported table come from.</summary>
    public enum PdfExcelHeaderRow {
        /// <summary>The header row the table detection found. A table without one keeps every source row as data.</summary>
        Detected = 0,
        /// <summary>
        /// The detected header row, or the first row of a table that has none. The first row then becomes the column names
        /// instead of a data row.
        /// </summary>
        FirstRow = 1
    }

    /// <summary>
    /// Options for extracting logical PDF tables into an Excel workbook.
    /// </summary>
    /// <remarks>
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the saved workbook. The import parses source values with
    /// <see cref="NumericCulture"/> and <see cref="DateTimeCulture"/> and writes typed cells, so <see cref="OfficeOutputOptions.Culture"/>
    /// must stay null; it reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null too.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class PdfExcelExportOptions : OfficeOutputOptions {
        private PdfLogicalTableContinuationOptions _tableContinuation = new PdfLogicalTableContinuationOptions() {
        // Imports keep repeated body rows and merge every compatible continuation unless asked otherwise.
        SuppressRepeatedBodyHeaderRows = false,
        MinConfidence = 0D
    };
        private OfficeIMO.Pdf.PdfLoadOptions _readOptions = new();
        private ExcelTableStyle? _tableStyle;
        private CultureInfo _numericCulture = CultureInfo.InvariantCulture;

        /// <summary>Cancellation observed at table, row, and column-analysis boundaries. Set on the call's copy.</summary>
        internal CancellationToken CancellationToken { get; set; }

        /// <summary>
        /// Semantic-read settings (page selection, pipeline and profile) used when importing an opened <see cref="OfficeIMO.Pdf.PdfDocument"/>.
        /// Pages are parsed with the settings the document was opened with. This setting is ignored when the source is already an
        /// <see cref="OfficeIMO.Pdf.PdfDocumentReadResult"/>.
        /// </summary>
        public OfficeIMO.Pdf.PdfLoadOptions ReadOptions {
            get => _readOptions;
            set => _readOptions = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>Maximum body rows to import per detected table. Null imports all rows; a value must be positive.</summary>
        public int? MaxRows { get; set; }

        /// <summary>
        /// Worksheet name prefix used before the source page and table coordinates.
        /// </summary>
        public string SheetNamePrefix { get; set; } = "PDF";

        /// <summary>
        /// Excel table name prefix used before the source page and table coordinates.
        /// </summary>
        public string TableNamePrefix { get; set; } = "PdfTable";

        /// <summary>
        /// Excel table style of the imported tables. Unless set, tables look as they do in the PDF: with its fills, borders, merged
        /// cells and header rows, and with <see cref="ExcelTableStyle.TableStyleMedium2"/> where the PDF draws none.
        /// </summary>
        /// <remarks>
        /// An Excel table has a single header row and no merged cells, so tables with several header rows or merged cells are written
        /// as plain cells. Setting a style makes every table an Excel table in that style, with its header rows joined into one.
        /// </remarks>
        public ExcelTableStyle TableStyle {
            get => _tableStyle ?? ExcelTableStyle.TableStyleMedium2;
            set => _tableStyle = value;
        }

        /// <summary>Whether tables keep the look of the PDF, because no style was asked for.</summary>
        internal bool KeepsSourceLook => _tableStyle is null;

        /// <summary>
        /// When true, created Excel tables include a table-scoped AutoFilter. Tables written as plain cells get one on their last header row,
        /// unless cells are merged among their data.
        /// </summary>
        public bool IncludeAutoFilter { get; set; } = true;

        /// <summary>
        /// When true, worksheet columns are auto-fitted after the table is inserted.
        /// With <see cref="PreserveColumnProportions"/>, the fitted total supplies the width budget
        /// before detected proportions determine individual column widths.
        /// </summary>
        public bool AutoFitColumns { get; set; } = true;

        /// <summary>
        /// When true, redistributes the worksheet column-width budget using the detected PDF column proportions.
        /// Default false retains content-based auto-fit or worksheet default widths.
        /// </summary>
        /// <remarks>
        /// <see cref="AutoFitColumns"/> selects a content-fitted total or, when false, the worksheet default-width total.
        /// Detected proportions take precedence over individual content-fit widths and may leave some text unfitted.
        /// If any mapped width would exceed Excel's 255-character limit, one common scale reduces the total to retain the proportions.
        /// Canonical visual column strips supply the proportions when available; otherwise native column ranges are used.
        /// Missing, mismatched, non-positive or non-finite column geometry retains the existing widths.
        /// Quarter-turn tables use their visual progression axis. Widths are relative Excel character units;
        /// physical PDF dimensions, authored ruling boundaries and exact spreadsheet printer geometry are not guaranteed.
        /// ODS conversion uses the same widths with the spreadsheet owner's approximate unit conversion.
        /// </remarks>
        public bool PreserveColumnProportions { get; set; }

        /// <summary>Column value kinds written as typed cells. Defaults to <see cref="PdfExcelTypedColumns.All"/>.</summary>
        public PdfExcelTypedColumns TypedColumns { get; set; } = PdfExcelTypedColumns.All;

        /// <summary>
        /// Culture used when parsing detected numeric PDF table values before writing typed Excel cells.
        /// When left as the invariant culture, the decimal separator (comma or point) is inferred from the document's
        /// table values; mixed or ambiguous separators are reported in the conversion diagnostics.
        /// </summary>
        public CultureInfo NumericCulture {
            get => _numericCulture;
            set => _numericCulture = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>
        /// Optional culture used when parsing dates, date-times, and clock times. When null, date conversion accepts only
        /// unambiguous invariant year-first forms and clock times use invariant culture.
        /// </summary>
        [PowerForge.Fluent.NoFluent]
        public CultureInfo? DateTimeCulture { get; set; }

        [PowerForge.Fluent.FluentMutator]
        internal void SetDateTimeCulture(CultureInfo? value) => DateTimeCulture = value;

        /// <summary>
        /// How tables split across adjacent pages are recognized and merged. Defaults to the values of
        /// <see cref="PdfLogicalTableContinuationOptions"/>, except that repeated body rows are kept and any compatible continuation
        /// is merged (<see cref="PdfLogicalTableContinuationOptions.MinConfidence"/> 0). Its <see cref="PdfLogicalTableContinuationOptions.MaxRows"/> must stay 0;
        /// limit rows with <see cref="MaxRows"/>.
        /// </summary>
        public PdfLogicalTableContinuationOptions TableContinuation {
            get => _tableContinuation;
            set => _tableContinuation = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>
        /// Worksheet name used when no tables are detected, keeping the produced workbook valid.
        /// </summary>
        public string EmptyWorkbookSheetName { get; set; } = "PDF Tables";

        /// <summary>Where column names come from. Defaults to <see cref="PdfExcelHeaderRow.Detected"/>, which keeps every source row.</summary>
        public PdfExcelHeaderRow HeaderRow { get; set; }

        /// <summary>Creates an independent copy of these settings. Never validates.</summary>
        public PdfExcelExportOptions Clone() => (PdfExcelExportOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            var copy = new PdfExcelExportOptions {
                ReadOptions = ReadOptions.Clone(),
                MaxRows = MaxRows,
                SheetNamePrefix = SheetNamePrefix,
                TableNamePrefix = TableNamePrefix,
                _tableStyle = _tableStyle,
                IncludeAutoFilter = IncludeAutoFilter,
                AutoFitColumns = AutoFitColumns,
                PreserveColumnProportions = PreserveColumnProportions,
                TypedColumns = TypedColumns,
                NumericCulture = NumericCulture is { IsReadOnly: false } ? (System.Globalization.CultureInfo)NumericCulture.Clone() : NumericCulture,
                DateTimeCulture = DateTimeCulture is { IsReadOnly: false } ? (System.Globalization.CultureInfo)DateTimeCulture.Clone() : DateTimeCulture,
                TableContinuation = CopyTableContinuation(TableContinuation),
                EmptyWorkbookSheetName = EmptyWorkbookSheetName,
                HeaderRow = HeaderRow
            };
            CopyOutputOptionsTo(copy);
            return copy;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            RejectCulture("Excel");
            if (Progress != null) throw new ArgumentException("PDF to Excel conversion reports no progress, so Progress must stay null.", nameof(Progress));
            if (MaxRows is < 1) throw new ArgumentOutOfRangeException(nameof(MaxRows), MaxRows, "The row limit must be positive; use null to import all rows.");
#pragma warning disable CA2263 // Generic Enum.IsDefined is unavailable on netstandard2.0.
            if (!Enum.IsDefined(typeof(PdfExcelHeaderRow), HeaderRow)) throw new ArgumentOutOfRangeException(nameof(HeaderRow));
#pragma warning restore CA2263
            if ((TypedColumns & ~PdfExcelTypedColumns.All) != 0) throw new ArgumentOutOfRangeException(nameof(TypedColumns));
            if (SheetNamePrefix == null) throw new ArgumentNullException(nameof(SheetNamePrefix));
            if (TableNamePrefix == null) throw new ArgumentNullException(nameof(TableNamePrefix));
            if (EmptyWorkbookSheetName == null) throw new ArgumentNullException(nameof(EmptyWorkbookSheetName));
            if (TableContinuation.MaxRows != 0) {
                throw new ArgumentException("Set MaxRows on PdfExcelExportOptions instead of TableContinuation.MaxRows.", nameof(TableContinuation));
            }
            PdfLogicalTableContinuationOptions.Resolve(TableContinuation);
        }

        /// <summary>The copy an entry point works on: validated, with read-only cultures.</summary>
        internal static PdfExcelExportOptions CreateEffective(PdfExcelExportOptions? options) {
            PdfExcelExportOptions effective = (options ?? new PdfExcelExportOptions()).Clone();
            effective.Validate();
            effective.NumericCulture = CultureInfo.ReadOnly((CultureInfo)effective.NumericCulture.Clone());
            if (effective.DateTimeCulture != null) effective.DateTimeCulture = CultureInfo.ReadOnly((CultureInfo)effective.DateTimeCulture.Clone());
            return effective;
        }

        /// <summary>The continuation policy for one call, with this import's row limit.</summary>
        internal PdfLogicalTableContinuationOptions CreateTableContinuation(int maxRows) => new PdfLogicalTableContinuationOptions {
            MaxRows = maxRows,
            MergePageContinuations = TableContinuation.MergePageContinuations,
            SuppressRepeatedBodyHeaderRows = TableContinuation.SuppressRepeatedBodyHeaderRows,
            MaxSegmentsPerTable = TableContinuation.MaxSegmentsPerTable,
            GeometryTolerance = TableContinuation.GeometryTolerance,
            MinConfidence = TableContinuation.MinConfidence
        };

        private static PdfLogicalTableContinuationOptions CopyTableContinuation(PdfLogicalTableContinuationOptions source) => new PdfLogicalTableContinuationOptions {
            MaxRows = source.MaxRows,
            MergePageContinuations = source.MergePageContinuations,
            SuppressRepeatedBodyHeaderRows = source.SuppressRepeatedBodyHeaderRows,
            MaxSegmentsPerTable = source.MaxSegmentsPerTable,
            GeometryTolerance = source.GeometryTolerance,
            MinConfidence = source.MinConfidence
        };
    }
}
