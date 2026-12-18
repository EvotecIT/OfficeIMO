namespace OfficeIMO.Excel {
    /// <summary>
    /// Configures package-native tabular Excel exports.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelWriterOptions : OfficeOutputOptions {
        private ExcelSaveOptions _saveOptions = new();

        /// <summary>
        /// Rejects settings that require materializing the source rows before writing.
        /// For data readers, disable shared strings and automatic sizing.
        /// XLSX and XLSB writers bound row ingestion. XLS requires native record and shared-string
        /// buffering and rejects this option. Explicit XLSX final save policies may require a resource-limited document finalization phase.
        /// </summary>
        public bool RequireStreaming { get; set; }

        /// <summary>File format that <see cref="ExcelDocument.CreateWriter(string, ExcelWriterOptions?)"/> writes. Defaults to XLSX.</summary>
        /// <remarks>XLSX and XLSB stream rows. XLS stages native BIFF records; text uses inline labels unless SharedStrings is set or it exceeds 255 characters.
        /// Binary formats write plain worksheets and reject tables, automatic sizing and declared styles.</remarks>
        public ExcelFileFormat Format { get; set; } = ExcelFileFormat.Xlsx;

        /// <summary>Theme of a workbook created by <see cref="ExcelDocument.CreateWriter(string, ExcelWriterOptions?)"/>. Null uses <see cref="OfficeTheme.Modern"/>.</summary>
        public OfficeTheme? Theme { get; set; }

        /// <summary>Keeps the destination stream open after the writer is disposed. Applies to stream writers only. Defaults to true;
        /// set it to false to hand the stream to the writer.</summary>
        public bool LeaveOpen { get; set; } = true;

        /// <summary>Worksheet name.</summary>
        public string SheetName { get; set; } = "Data";

        /// <summary>Top-left cell for streamed output, including an optional title. Defaults to A1.</summary>
        public string Address { get; set; } = "A1";

        /// <summary>Optional bold title placed immediately above the exported headers or data.</summary>
        public string? Title { get; set; }

        /// <summary>Uses a bold font for exported headers.</summary>
        public bool BoldHeaders { get; set; }

        /// <summary>Freezes rows through the exported header, accounting for placement and title.</summary>
        public bool FreezeHeader { get; set; }

        /// <summary>Freezes columns through the first exported column.</summary>
        public bool FreezeFirstColumn { get; set; }

        /// <summary>Native header-based number formats resolved against the final table schema.</summary>
        public ExcelColumnFormatPlan? ColumnFormat { get; set; }

        /// <summary>Skips number-format rules whose headers are absent from the final schema.</summary>
        public bool IgnoreMissingColumnFormat { get; set; }

        /// <summary>Supplied core or application document properties, including the Author and Application aliases.</summary>
        public IReadOnlyDictionary<string, object?>? DocumentProperties { get; set; }

        /// <summary>
        /// Final native save policy. Formula evaluation, validation, encryption and the other save passes run in a
        /// resource-limited finalization phase after bounded row ingestion; the default policy writes the rows directly.
        /// </summary>
        public ExcelSaveOptions SaveOptions {
            get => _saveOptions;
            set => _saveOptions = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>Optional first-column emphasis on a streamed table.</summary>
        public bool ShowFirstColumn { get; set; }

        /// <summary>Optional last-column emphasis on a streamed table.</summary>
        public bool ShowLastColumn { get; set; }

        /// <summary>Enables alternating table row stripes. Defaults to true.</summary>
        public bool ShowRowStripes { get; set; } = true;

        /// <summary>Enables alternating table column stripes.</summary>
        public bool ShowColumnStripes { get; set; }

        /// <summary>Writes column names as the first worksheet row.</summary>
        public bool IncludeHeaderRow { get; set; } = true;

        /// <summary>Creates an Excel table over the exported range.</summary>
        public bool CreateTable { get; set; }

        /// <summary>Optional Excel table name.</summary>
        public string? TableName { get; set; }

        /// <summary>Excel table style used when <see cref="CreateTable"/> is enabled.</summary>
        public ExcelTableStyle TableStyle { get; set; } = ExcelTableStyle.TableStyleMedium2;

        /// <summary>Includes table filter buttons when a table is created.</summary>
        public bool IncludeAutoFilter { get; set; } = true;

        /// <summary>Calculates worksheet column widths from exported values.</summary>
        public bool AutoFit { get; set; }

        /// <summary>Uses the workbook's CellValue date and time number formats.</summary>
        public bool CellValueNumberFormats { get; set; }

        /// <summary>
        /// Writes explicit row and cell references, as Excel does. Turning it off roughly halves the package and
        /// speeds up writing; Excel still opens the file, but some other readers and tools require cell references.
        /// </summary>
        public bool IncludeCellReferences { get; set; } = true;

        /// <summary>
        /// Requests shared-string storage. XLSX and XLSB row writers reject this setting; use an editable
        /// workbook for shared-string planning. Defaults to false (inline text). XLS then writes text up to
        /// 255 characters as inline labels and longer text to the shared-string table, which holds all
        /// text when this is true.
        /// </summary>
        public bool SharedStrings { get; set; }

        /// <summary>Excel date system used for temporal values.</summary>
        public ExcelDateSystem DateSystem { get; set; } = ExcelDateSystem.NineteenHundred;

        /// <summary>
        /// How <see cref="DateTimeOffset"/> values are written. Defaults to <see cref="ExcelDateTimeOffsetWriteMode.Text"/>,
        /// which keeps the offset; <see cref="ExcelDateTimeOffsetWriteMode.Serial"/> writes local-time date serials.
        /// </summary>
        public ExcelDateTimeOffsetWriteMode DateTimeOffsetWriteMode { get; set; }

        /// <summary>
        /// Named complete styles, copied and compiled before reading source rows or preparing the
        /// first row. Styles cannot be registered during a row callback. Memory depends on the
        /// declared catalog and columns.
        /// </summary>
        public IReadOnlyDictionary<string, ExcelStyleDefinition>? Styles { get; set; }

        /// <summary>
        /// Optional declared style used as the default for each data row. Headers are excluded.
        /// Row defaults override column defaults as complete styles, without merging properties.
        /// </summary>
        public string? DefaultRowStyle { get; set; }

        /// <summary>
        /// Declared defaults for 1-based columns within the exported schema. Column formatting
        /// applies to the entire worksheet column, including headers and cells outside the data range.
        /// </summary>
        public IReadOnlyDictionary<int, string>? ColumnStyles { get; set; }

        internal ExcelTabularStylePlan? StylePlan { get; set; }

        /// <summary>Creates an independent copy, including the nested save options, column formats, styles and the supplied dictionaries.</summary>
        public ExcelWriterOptions Clone() => (ExcelWriterOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            var copy = (ExcelWriterOptions)MemberwiseClone();
            CopyOutputOptionsTo(copy);
            copy._saveOptions = _saveOptions.Clone();
            copy.DocumentProperties = DocumentProperties?.ToDictionary(item => item.Key, item => item.Value, StringComparer.Ordinal);
            copy.Styles = Styles?.ToDictionary(item => item.Key, item => item.Value?.Copy()!, StringComparer.Ordinal);
            copy.ColumnFormat = ColumnFormat?.Copy();
            copy.ColumnStyles = ColumnStyles?.ToDictionary(item => item.Key, item => item.Value);
            return copy;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            RejectCulture("Excel writer");
            if (Progress != null) throw new ArgumentException("The Excel writer reports no progress, so Progress must stay null.", nameof(Progress));
            if (string.IsNullOrWhiteSpace(SheetName)) throw new ArgumentException("SheetName must not be empty.", nameof(SheetName));
            if (string.IsNullOrWhiteSpace(Address)) throw new ArgumentException("Address must not be empty.", nameof(Address));
            var (row, column) = ExcelA1.ParseCellRef(Address);
            if (row < 1 || row > ExcelA1.MaxRows || column < 1 || column > ExcelA1.MaxColumns)
                throw new ArgumentOutOfRangeException(nameof(Address), Address, "Address must be a cell reference inside the worksheet, such as A1.");
            if (!Enum.IsDefined(typeof(ExcelTableStyle), TableStyle)) throw new ArgumentOutOfRangeException(nameof(TableStyle));
            if (!Enum.IsDefined(typeof(ExcelDateSystem), DateSystem)) throw new ArgumentOutOfRangeException(nameof(DateSystem));
            if (!Enum.IsDefined(typeof(ExcelDateTimeOffsetWriteMode), DateTimeOffsetWriteMode))
                throw new ArgumentOutOfRangeException(nameof(DateTimeOffsetWriteMode));
            _saveOptions.Validate();
            foreach (KeyValuePair<string, ExcelStyleDefinition> style in Styles ?? new Dictionary<string, ExcelStyleDefinition>()) {
                if (style.Value == null) throw new ArgumentException($"The style '{style.Key}' has no definition.", nameof(Styles));
                style.Value.Snapshot();
            }
            ExcelTabularStylePlan.ValidateSelections(this);
        }
    }
}
