using System.Globalization;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Reading options controlling conversion behavior and execution policy.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelReaderOptions {
        /// <summary>Password used when opening an encrypted workbook.</summary>
        public string? Password { get; set; }

        private int _maxSharedStringItems = 1_000_000;
        private int _maxSharedStringItemCharacters = 32_767;
        private long _maxSharedStringCharacters = 64L * 1024L * 1024L;
        private long _maxInputBytes = 512L * 1024L * 1024L;
        private int _schemaSampleRows = 1_024;
        private int _maxXlsbCells = 4_000_000;
        private int _maxXlsbLogicalRows = 1_048_576;
        private int _maxWorksheets = 16_384;
        private int _maxMetadataPartBytes = 16 * 1024 * 1024;
        private long _maxXmlDataReaderBufferedCharacters = 32L * 1024L * 1024L;

        /// <summary>
        /// Gets or sets the worksheet exposed by <see cref="ExcelDocument.OpenReader(string, ExcelReaderOptions?, CancellationToken)"/>.
        /// When omitted, worksheets are exposed in workbook order through
        /// <see cref="System.Data.Common.DbDataReader.NextResult"/>.
        /// </summary>
        public string? SheetName { get; set; }

        /// <summary>
        /// Gets or sets the zero-based worksheet index exposed by an Excel data reader.
        /// Cannot be combined with <see cref="SheetName"/>.
        /// </summary>
        public int? SheetIndex { get; set; }

        /// <summary>
        /// Gets or sets an optional A1 range exposed from each selected worksheet.
        /// When omitted, the worksheet used range is exposed.
        /// </summary>
        public string? A1Range { get; set; }

        /// <summary>Gets or sets whether the first row supplies column names.</summary>
        public bool HasHeaderRow { get; set; } = true;

        /// <summary>
        /// Gets or sets whether the data-reader schema is inferred from worksheet values.
        /// Native cell values are preserved regardless of this setting.
        /// </summary>
        /// <remarks>
        /// Field types describe the rows sampled within <see cref="SchemaSampleRows"/>. Values are not converted to the
        /// inferred type, so a row after the sample can return a different type; for example a column sampled as
        /// <see cref="double"/> returns a <see cref="DateTime"/> for a later date-formatted cell, and a date-formatted
        /// serial with no calendar date returns a <see cref="double"/>. Check the value type, or raise
        /// <see cref="SchemaSampleRows"/>, when later rows can differ.
        /// </remarks>
        public bool InferSchema { get; set; }

        /// <summary>
        /// Gets or sets whether the selected XLSX worksheet should be decompressed on a
        /// background worker while workbook metadata is parsed. The default is false.
        /// </summary>
        /// <remarks>
        /// Prefetch is bounded by the existing package-part limits and is most useful for large,
        /// compressed worksheets on machines with spare CPU capacity. It does not weaken package
        /// validation or change row ordering.
        /// </remarks>
        public bool EnableWorksheetPrefetch { get; set; }

        /// <summary>
        /// Returns XLSX and XLSB rows from the forward-only data reader while the rest of the worksheet
        /// is still being decompressed and validated, instead of validating the whole worksheet before
        /// the first row. Defaults to <c>false</c>.
        /// </summary>
        /// <remarks>
        /// Every returned row has been fully parsed and checked, but the rows before an invalid cell
        /// may already have been delivered when the reader reaches that cell. It then raises the same
        /// exception, naming the same cell, that the default mode raises before its first row.
        /// Problems found only by the final check of the worksheet are raised by the last <c>Read</c>.
        /// A valid worksheet that single-pass reading cannot return with the default mode's columns and
        /// values raises <see cref="NotSupportedException"/> at the row concerned: in XLSX, later content
        /// the fast reader cannot index; in XLSB, a later cell outside the header row's columns.
        /// The option applies on .NET 8 and later to worksheets of 1 MB or more, when no diagnostics or
        /// diagnostic callbacks are requested, parallelism is not capped at one and the execution policy
        /// allows background work, with <see cref="A1Range"/> and <see cref="CellValueConverter"/> not set:
        /// XLSX worksheets of up to 256 MB that declare their dimension, and XLSB worksheets of up to 64 MB read with a
        /// header row. Larger worksheets use the default mode. On .NET Framework and .NET Standard, with a sequential execution policy,
        /// for other worksheets and in the XLS reader, the reader always validates before the first row.
        /// </remarks>
        public bool EnableSinglePassReading { get; set; }

        /// <summary>
        /// Validates the whole XLSX worksheet before the data reader returns its first row. Defaults to
        /// <c>false</c>: worksheets of 1 MB or more that declare their dimension are decompressed and checked on
        /// background threads while rows are returned.
        /// </summary>
        /// <remarks>
        /// <para>
        /// By default every returned row has been fully checked, but an invalid cell or malformed XML later in the
        /// worksheet raises its exception from the <c>Read</c> that reaches it, after the rows before it were
        /// returned. Problems in content after the last row are raised by the last <c>Read</c>. Rows the fast reader
        /// cannot prove by itself, such as formulas with attributes, are returned once a full XML check of a second
        /// read of the worksheet has passed them; content it cannot index, such as CDATA sections, is read on with the
        /// general XML reader, with the same values. The columns come from the worksheet's declared dimension, which Excel and
        /// OfficeIMO's streaming writer record; a later cell outside it raises <see cref="InvalidDataException"/> at
        /// that row. A worksheet without a dimension is validated before the first row.
        /// </para>
        /// <para>
        /// Set this option when a part-way failure cannot be handled, for example when rows are applied as they
        /// are read. The reader then raises any error before the first row, as earlier versions did, and holds the
        /// worksheet in memory or decompresses it twice to do so.
        /// </para>
        /// <para>
        /// Reading while validating uses a background thread, and a second one while the full XML check runs. Set <see cref="Execution"/>.Mode to
        /// <see cref="ExcelExecutionMode.Sequential"/> to read on the calling thread only; the reader then validates
        /// the whole worksheet first. Smaller worksheets, .NET Framework and .NET Standard, <see cref="A1Range"/>,
        /// <see cref="CellValueConverter"/>, <see cref="EnableSinglePassReading"/>, XLSB and XLS keep
        /// their existing reading modes.
        /// </para>
        /// </remarks>
        public bool ValidateWorksheetBeforeFirstRow { get; set; }

        // XLSX worksheets at least this large are qualified and read through a bounded window of the inflated part.
        // Smaller ones keep the single-buffer reader, which indexes in parallel. Tests lower both values.
        internal int WindowedWorksheetMinimumBytes { get; set; } = 64 * 1024 * 1024;

        internal int WorksheetWindowBytes { get; set; } = 1024 * 1024;

        /// <summary>Gets or sets the maximum rows sampled when schema inference is enabled.</summary>
        public int SchemaSampleRows {
            get => _schemaSampleRows;
            set {
                if (value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "Schema sample rows must be greater than zero.");
                }

                _schemaSampleRows = value;
            }
        }

        /// <summary>Maximum workbook bytes buffered by the Excel reader APIs. Default: 512 MiB.</summary>
        /// <remarks>Configured byte admission failures report the binding native limit through OfficeLimitExceededException.</remarks>
        public long MaxInputBytes {
            get => _maxInputBytes;
            set {
                if (value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "Workbook input limit must be greater than zero.");
                }

                _maxInputBytes = value;
            }
        }

        /// <summary>
        /// Maximum worksheet definitions accepted while reading workbook metadata. Default: 16,384.
        /// </summary>
        public int MaxWorksheets {
            get => _maxWorksheets;
            set {
                if (value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "Worksheet limit must be greater than zero.");
                }

                _maxWorksheets = value;
            }
        }

        /// <summary>
        /// Maximum decompressed bytes accepted from one workbook metadata part. Default: 16 MiB.
        /// Worksheet data, shared strings, and styles retain their format-specific limits.
        /// </summary>
        public int MaxMetadataPartBytes {
            get => _maxMetadataPartBytes;
            set {
                if (value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "Metadata part limit must be greater than zero.");
                }

                _maxMetadataPartBytes = value;
            }
        }

        /// <summary>Maximum columns exposed by one range data reader.</summary>
        public int MaxDataReaderColumns { get; set; } = 16_384;

        /// <summary>Maximum worksheet rows materialized in one data-reader chunk.</summary>
        public int MaxDataReaderChunkRows { get; set; } = 8_192;

        /// <summary>Maximum rows retained for data-reader schema inference.</summary>
        public int MaxDataReaderSchemaSampleRows { get; set; } = 4_096;

        /// <summary>
        /// Maximum cells materialized by a data-reader chunk or schema sample. XLSX and XLSB rows of 256 or more columns
        /// count the values they hold, not the blank cells between them. One XLSX row has to fit by its full width when a
        /// range is named.
        /// </summary>
        public long MaxDataReaderBufferedCells { get; set; } = 1_000_000L;

        /// <summary>
        /// Maximum decoded characters charged during XML data-reader preparation or
        /// streaming in one physical row, or across all buffered out-of-order rows.
        /// Default: 32 Mi characters.
        /// </summary>
        /// <remarks>
        /// Raw values, formula text, inline text, and resolved string values count
        /// conservatively, including replaced cell records. Exceeding this limit throws
        /// <see cref="InvalidDataException"/> and makes that range reader unusable until closed.
        /// This is not a total memory limit: the framework XML parser can buffer an
        /// individual CDATA or attribute node before these characters are charged.
        /// Indexed UTF-8 and package worksheet-chunk
        /// caches retain their existing limits; objects created by a custom converter
        /// are not bounded by this option.
        /// </remarks>
        public long MaxXmlDataReaderBufferedCharacters {
            get => _maxXmlDataReaderBufferedCharacters;
            set {
                if (value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "XML data-reader character limit must be greater than zero.");
                }

                _maxXmlDataReaderBufferedCharacters = value;
            }
        }

        /// <summary>
        /// Maximum populated cell records accepted across one XLSB workbook. Default: 4,000,000.
        /// This is an aggregate safety limit, independent of per-chunk data-reader buffering.
        /// </summary>
        public int MaxXlsbCells {
            get => _maxXlsbCells;
            set {
                if (value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "XLSB cell limit must be greater than zero.");
                }

                _maxXlsbCells = value;
            }
        }

        /// <summary>
        /// Maximum logical rows emitted across one XLSB workbook data-reader operation. Default: 1,048,576.
        /// Sparse row gaps consume this aggregate budget just like populated rows.
        /// </summary>
        public int MaxXlsbLogicalRows {
            get => _maxXlsbLogicalRows;
            set {
                if (value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "XLSB logical-row limit must be greater than zero.");
                }

                _maxXlsbLogicalRows = value;
            }
        }

        /// <summary>Maximum cells materialized by one dense range read. Default: 1,000,000.</summary>
        public long MaxRangeCells { get; set; } = 1_000_000L;

        /// <summary>Maximum out-of-order rows retained by one typed streaming read. Default: 8,192.</summary>
        public int MaxPendingTypedRows { get; set; } = 8_192;

        /// <summary>
        /// Execution policy used to decide Sequential vs Parallel conversion.
        /// Reuses the writer-side policy for symmetry.
        /// </summary>
        public OfficeIMO.Excel.ExcelExecutionPolicy Execution { get; private set; } = new();

        /// <summary>
        /// Use cached formula results when present; otherwise returns the formula string.
        /// </summary>
        public bool UseCachedFormulaResult { get; set; } = true;

        /// <summary>
        /// Interpret numeric cells with a date-like number format as DateTime.
        /// Calendar formats use the workbook date system; time-only and elapsed formats
        /// use OLE Automation dates as a carrier for the unshifted time serial.
        /// </summary>
        public bool TreatDatesUsingNumberFormat { get; set; } = true;

        /// <summary>
        /// Culture used when parsing numbers and dates stored as strings, and for column names taken from number or date cells.
        /// </summary>
        public CultureInfo Culture { get; set; } = CultureInfo.InvariantCulture;

        /// <summary>Cancellation observed while opening and streaming workbook data; set from the call's token.</summary>
        internal CancellationToken CancellationToken { get; set; }

        /// <summary>
        /// When true, matrix/range readers fill unspecified cells with nulls.
        /// </summary>
        public bool FillBlanksInRanges { get; set; } = true;

        /// <summary>
        /// Normalize headers for object mapping by trimming and collapsing whitespace.
        /// </summary>
        public bool NormalizeHeaders { get; set; } = true;

        /// <summary>
        /// When true, numeric cells are returned as decimal where possible; otherwise double is used.
        /// </summary>
        public bool NumericAsDecimal { get; set; } = false;

        /// <summary>
        /// When true, DataTable reads infer stable column types from the materialized range.
        /// Mixed-type columns stay object-typed.
        /// </summary>
        public bool InferDataTableColumnTypes { get; set; } = true;

        /// <summary>
        /// When true, typed object readers throw if selected headers cannot be mapped
        /// deterministically to writable properties.
        /// </summary>
        public bool StrictTypedMapping { get; set; } = false;

        /// <summary>
        /// When automatically mapping worksheet rows to typed objects, omit data rows with no stored value
        /// in any column bound to the destination type. Formatting and values in unmapped columns
        /// do not keep a row. Cell-value converters do not affect this decision. Defaults to false.
        /// </summary>
        public bool SkipEmptyMappedRows { get; set; }

        /// <summary>
        /// Optional cell-level converter hook. If provided and it returns a handled value,
        /// the built-in conversion pipeline is skipped and the returned value is used.
        /// </summary>
        public Func<ExcelCellContext, ExcelCellValue>? CellValueConverter { get; set; }

        /// <summary>
        /// Displayed-text mode used by extraction readers: numeric cells with a formatted style become the text that
        /// format displays. Null keeps typed values.
        /// </summary>
        internal ExcelCellDisplayText? DisplayText { get; set; }

        /// <summary>
        /// Optional type conversion hook used by typed readers (ReadColumnAs/ReadRowsAs/ReadRangeAs and object mapping).
        /// If it returns ok=true, its value is used; otherwise the built-in converter is used.
        /// </summary>
        public Func<object, Type, CultureInfo, (bool ok, object? value)>? TypeConverter { get; set; }

        /// <summary>
        /// Gets or sets whether typed mapping failures may include source values.
        /// Defaults to <see cref="DataMappingErrorValuePolicy.Include"/> for compatibility.
        /// </summary>
        public DataMappingErrorValuePolicy MappingErrorValuePolicy { get; set; } = DataMappingErrorValuePolicy.Include;

        /// <summary>
        /// Gets or sets the exact date/time formats of text cells in the whole workbook, used when rows are read into
        /// objects and by the data reader's date getters. Text that matches none of them is a conversion error unless
        /// <see cref="AllowOtherDateTimeFormats"/> is set. Date cells and numbers are not affected. A column's own
        /// <see cref="RowMappingColumnOptions.DateTimeFormats"/> take precedence.
        /// </summary>
        public string[]? DateTimeFormats { get; set; }

        /// <summary>
        /// Gets or sets whether text that matches none of <see cref="DateTimeFormats"/> is still parsed as ISO 8601 or by
        /// the rules of <see cref="Culture"/>. Default is <c>false</c>.
        /// </summary>
        public bool AllowOtherDateTimeFormats { get; set; }

        /// <summary>
        /// Gets or sets the collection that receives the cells that cannot be converted when rows are read into objects.
        /// Rows with such a cell are left out and reading goes on. Default is <see langword="null"/>: the first one throws
        /// <see cref="DataMappingException"/>.
        /// </summary>
        public DataMappingErrorCollection? MappingErrors { get; set; }

        /// <summary>
        /// Maximum number of entries loaded from the workbook shared-string table.
        /// This protects readers from malformed workbooks that advertise or contain
        /// unbounded shared-string tables.
        /// </summary>
        public int MaxSharedStringItems {
            get => _maxSharedStringItems;
            set {
                if (value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "Shared-string item limit must be greater than zero.");
                }

                _maxSharedStringItems = value;
            }
        }

        /// <summary>
        /// Maximum character length for one shared-string item. The default matches
        /// Excel's worksheet cell text limit.
        /// </summary>
        public int MaxSharedStringItemCharacters {
            get => _maxSharedStringItemCharacters;
            set {
                if (value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "Shared-string item character limit must be greater than zero.");
                }

                _maxSharedStringItemCharacters = value;
            }
        }

        /// <summary>
        /// Maximum aggregate characters loaded from the shared-string table.
        /// </summary>
        public long MaxSharedStringCharacters {
            get => _maxSharedStringCharacters;
            set {
                if (value <= 0) {
                    throw new ArgumentOutOfRangeException(nameof(value), "Shared-string aggregate character limit must be greater than zero.");
                }

                _maxSharedStringCharacters = value;
            }
        }

        /// <summary>
        /// Initializes reading defaults and per-operation thresholds.
        /// </summary>
        public ExcelReaderOptions() {
            Execution.OperationThresholds["ReadRange"] = 100_000;
            Execution.OperationThresholds["ReadRangeAsDataTable"] = 100_000;
            Execution.OperationThresholds["ReadObjects"] = 10_000;
            Execution.OperationThresholds["ReadObjectsAs"] = 100_000;
            Execution.OperationThresholds["ReadRangeStream"] = 100_000;
            Execution.OperationThresholds["ReadRows"] = 20_000;
        }

        /// <summary>
        /// Creates an independent options snapshot, including culture and execution thresholds.
        /// Converter and diagnostic delegates retain their caller-owned behavior.
        /// </summary>
        public ExcelReaderOptions Clone() {
            var clone = (ExcelReaderOptions)MemberwiseClone();
            clone.Execution = Execution.Clone();
            clone.DateTimeFormats = (string[]?)DateTimeFormats?.Clone();
            // The immutable singleton can be shared and retains invariant parsing eligibility.
            clone.Culture = ReferenceEquals(Culture, CultureInfo.InvariantCulture)
                ? CultureInfo.InvariantCulture
                : CultureInfo.ReadOnly((CultureInfo)Culture.Clone());
            return clone;
        }

        internal ExcelReaderOptions WithCancellationToken(CancellationToken cancellationToken) {
            // Without a caller token the reader keeps using these options as they are.
            if (!cancellationToken.CanBeCanceled) return this;
            var clone = (ExcelReaderOptions)MemberwiseClone();
            clone.CancellationToken = cancellationToken;
            return clone;
        }

        internal ExcelReaderOptions ForSheet(string sheetName, string? a1Range, CancellationToken cancellationToken) {
            var clone = (ExcelReaderOptions)MemberwiseClone();
            clone.SheetName = sheetName;
            clone.SheetIndex = null;
            clone.A1Range = a1Range;
            if (cancellationToken.CanBeCanceled) clone.CancellationToken = cancellationToken;
            return clone;
        }

        internal ExcelReaderOptions ForSheet(
            string sheetName,
            string? a1Range,
            bool hasHeaderRow,
            CancellationToken cancellationToken) {
            ExcelReaderOptions clone = ForSheet(sheetName, a1Range, cancellationToken);
            clone.HasHeaderRow = hasHeaderRow;
            return clone;
        }
    }
}
