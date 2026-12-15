namespace OfficeIMO.Excel {
    /// <summary>
    /// Optional behaviors applied during <see cref="ExcelDocument.Save(string, ExcelSaveOptions?, System.Threading.CancellationToken)"/> and
    /// <see cref="ExcelDocument.SaveAsync(string, ExcelSaveOptions?, System.Threading.CancellationToken)"/> to strengthen
    /// robustness and CI validation.
    /// </summary>
    /// <remarks>
    /// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>: a save throws before it writes
    /// when the file type can't keep content of an imported XLS or XLSB file. <see cref="OfficeLossPolicy.Report"/> writes it anyway
    /// and lists the loss in the returned <see cref="OfficeConversionReport"/>. The same policy covers a save to XLS or XLSB that
    /// meets content the format can't hold: <see cref="OfficeLossPolicy.Fail"/> throws <see cref="OfficeConversionException"/>
    /// listing all of it before writing, and <see cref="OfficeLossPolicy.Report"/> leaves it out (a formula keeps its cached
    /// value, and an edit to a loaded XLSB file that the native rewrite can't carry keeps the original content) and lists each
    /// kind of loss once per worksheet, naming every cell it affects. Content the XLS writer can't leave out still refuses the
    /// save with <see cref="OfficeConversionException"/> under either policy. Only content no valid XLS or XLSB file can hold,
    /// such as more rows or longer text than BIFF8 allows, throws <see cref="NotSupportedException"/> under either policy. A save
    /// to XLSX or XLTX always refuses macros.
    /// <see cref="OfficeOutputOptions.FileConflict"/> applies to saves with a path and <see cref="OfficeOutputOptions.MaxOutputBytes"/>
    /// limits the written workbook. Excel saves report no progress and write culture-invariant values, so
    /// <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelSaveOptions : OfficeOutputOptions {
        /// <summary>Creates save options that refuse loss.</summary>
        public ExcelSaveOptions() {
            LossPolicy = OfficeLossPolicy.Fail;
        }

        /// <summary>Returns an independent copy, preserving whether an output password was explicitly assigned.</summary>
        public ExcelSaveOptions Clone() => (ExcelSaveOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            var copy = (ExcelSaveOptions)MemberwiseClone();
            CopyOutputOptionsTo(copy);
            return copy;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            RejectCulture("Excel");
            if (Progress != null) throw new ArgumentException("Excel saves report no progress, so Progress must stay null.", nameof(Progress));
            if (!Enum.IsDefined(typeof(ExcelFileFormat), Format)) throw new ArgumentOutOfRangeException(nameof(Format));
            if (MaxInMemoryPackageBytes.HasValue && MaxInMemoryPackageBytes.Value <= 0) throw new ArgumentOutOfRangeException(nameof(MaxInMemoryPackageBytes));
            if (MaxTemporaryPackageBytes.HasValue && MaxTemporaryPackageBytes.Value <= 0) throw new ArgumentOutOfRangeException(nameof(MaxTemporaryPackageBytes));
            if (!Enum.IsDefined(typeof(OfficeSignatureMutationPolicy), SignatureMutationPolicy)) throw new ArgumentOutOfRangeException(nameof(SignatureMutationPolicy));
        }
        /// <summary>
        /// For XML Spreadsheet 2003 output, the measured maximum digit width of the workbook's default font at 96 DPI, which
        /// turns column widths from character units into points. When null (the default), installed font metrics are used,
        /// with a reported seven-pixel approximation when they are unavailable.
        /// </summary>
        public OfficeLength? DefaultFontMaximumDigitWidth { get; set; }

        /// <summary>
        /// Physical format for streams and byte output. File paths select their format by extension, and a <c>.xml</c> path
        /// writes <see cref="ExcelFileFormat.SpreadsheetMl2003"/>.
        /// </summary>
        public ExcelFileFormat Format { get; set; } = ExcelFileFormat.Xlsx;
        private string? _password;
        private bool _passwordSpecified;
        /// <summary>Output password. Assign null explicitly to remove encryption; an unset value preserves loaded encryption.</summary>
        public string? Password {
            get => _password;
            set { _password = value; _passwordSpecified = true; }
        }
        internal string? ResolvePassword(string? loadedPassword) => _passwordSpecified ? _password : loadedPassword;

        /// <summary>Default maximum package size materialized by save operations: 256 MiB.</summary>
        public static long DefaultMaxInMemoryPackageBytes => 256L * 1024L * 1024L;

        /// <summary>Default maximum temporary package size staged for a non-seekable destination: 256 MiB.</summary>
        public static long DefaultMaxTemporaryPackageBytes => 256L * 1024L * 1024L;

        /// <summary>
        /// Maximum package size that may be materialized in memory while saving. The default is
        /// 256 MiB. Set to <c>null</c> only for explicitly trusted, intentionally larger workbooks.
        /// </summary>
        public long? MaxInMemoryPackageBytes { get; set; } = DefaultMaxInMemoryPackageBytes;

        /// <summary>
        /// Maximum package size that may be staged in a temporary file when a target framework
        /// requires a seekable package destination. The default is 256 MiB. Set to <c>null</c>
        /// only for explicitly trusted, intentionally larger workbooks.
        /// </summary>
        public long? MaxTemporaryPackageBytes {
            get => _maxTemporaryPackageBytes;
            set { _maxTemporaryPackageBytes = value; HasTemporaryPackageLimit = true; }
        }
        private long? _maxTemporaryPackageBytes = DefaultMaxTemporaryPackageBytes;

        /// <summary>Whether the caller set the temporary limit, also when it set the default value.</summary>
        internal bool HasTemporaryPackageLimit { get; private set; }

        /// <summary>
        /// When true, attempts to repair common defined-name issues (duplicates, out-of-range LocalSheetId, #REF!) before save.
        /// </summary>
        public bool SafeRepairDefinedNames { get; set; }

        /// <summary>
        /// When true, checks the output package's relationships, worksheets and cell references before publication
        /// and throws if the structure is invalid.
        /// </summary>
        public bool ValidatePackage { get; set; }

        /// <summary>
        /// When true, performs a safety preflight on all worksheets before saving, removing empty containers
        /// (e.g., empty Hyperlinks/MergeCells), dropping orphaned drawing/header-footer references, and cleaning
        /// up invalid table references. This can prevent rare "Repaired Records" notices in Excel.
        /// </summary>
        public bool SafePreflight { get; set; }

        /// <summary>
        /// When true (the default), new and lightly edited workbooks are written by the direct package writers. When false, every save
        /// uses the standard save finalization path.
        /// </summary>
        internal bool FastPackageWriter { get; set; } = true;

        /// <summary>
        /// Selects string storage when creating a native XLSB workbook. <c>true</c> deduplicates
        /// text cells in a shared-string table; <c>false</c> writes inline strings. The default
        /// <c>null</c> preserves the normal inline output for new workbooks and the original
        /// storage of imported XLSB packages. Shared strings retain each distinct text value
        /// in memory during save. Explicit values are rejected for imported XLSB workbooks
        /// and for output formats other than XLSB before the destination is written.
        /// </summary>
        public bool? XlsbUseSharedStrings { get; set; }

        /// <summary>
        /// When true, evaluates supported formulas and writes cached values before this save.
        /// Unsupported formulas are preserved for Excel-compatible applications to calculate.
        /// </summary>
        public bool EvaluateFormulasBeforeSave { get; set; }

        /// <summary>
        /// When true, removes cached formula results before this save. Ignored when
        /// <see cref="EvaluateFormulasBeforeSave"/> is true.
        /// </summary>
        public bool ClearCachedFormulaResultsBeforeSave { get; set; }

        /// <summary>
        /// When true, marks formulas dirty before this save so Excel-compatible applications recalculate on open.
        /// </summary>
        public bool MarkFormulasDirtyBeforeSave { get; set; }

        /// <summary>
        /// When true, writes workbook calculation properties requesting a full recalculation on open.
        /// </summary>
        public bool ForceFullCalculationOnOpen { get; set; }

        /// <summary>
        /// When true, writes this save in the Strict Open XML form (ISO/IEC 29500-1, Strict conformance), as Excel's
        /// "Strict Open XML Spreadsheet" format does: Strict namespaces and relationship types and the workbook marked as
        /// Strict. Applies to XLSX-family output only. When false, a workbook loaded in the Strict form is saved
        /// in the Strict form again, including parts added since it was loaded, and every other workbook is saved in the
        /// Transitional form, which every spreadsheet application reads.
        /// </summary>
        public bool StrictOpenXml { get; set; }

        internal OfficeConversionLossPolicy ConversionLossPolicy {
            get => LossPolicy == OfficeLossPolicy.Report ? OfficeConversionLossPolicy.Allow : OfficeConversionLossPolicy.Block;
            set => LossPolicy = value == OfficeConversionLossPolicy.Allow ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        }

        /// <summary>
        /// Gets or sets how save operations handle digital-signature metadata. The safe default blocks
        /// package rewriting; removing or preserving invalidated markup must be selected explicitly.
        /// </summary>
        public OfficeSignatureMutationPolicy SignatureMutationPolicy { get; set; } =
            OfficeSignatureMutationPolicy.BlockSave;

        internal ExcelSaveOptions WithLossPolicy(OfficeConversionLossPolicy lossPolicy) {
            Validate();
            ExcelSaveOptions copy = Clone();
            copy.ConversionLossPolicy = lossPolicy;
            return copy;
        }
    }
}
