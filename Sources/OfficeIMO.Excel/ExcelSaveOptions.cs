namespace OfficeIMO.Excel {
    /// <summary>
    /// Optional behaviors applied during <see cref="ExcelDocument.Save(string, ExcelSaveOptions?)"/> and
    /// <see cref="ExcelDocument.SaveAsync(string, ExcelSaveOptions?, System.Threading.CancellationToken)"/> to strengthen
    /// robustness and CI validation.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelSaveOptions {
        /// <summary>Returns an independent copy, preserving whether an output password was explicitly assigned.</summary>
        public ExcelSaveOptions Clone() => (ExcelSaveOptions)MemberwiseClone();
        /// <summary>Native physical format for streams and byte output. File paths select their format by extension.</summary>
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
        public const long DefaultMaxInMemoryPackageBytes = 256L * 1024L * 1024L;

        /// <summary>Default maximum temporary package size staged for a non-seekable destination: 256 MiB.</summary>
        public const long DefaultMaxTemporaryPackageBytes = 256L * 1024L * 1024L;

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
        public long? MaxTemporaryPackageBytes { get; set; } = DefaultMaxTemporaryPackageBytes;

        /// <summary>
        /// When true, attempts to repair common defined-name issues (duplicates, out-of-range LocalSheetId, #REF!) before save.
        /// </summary>
        public bool SafeRepairDefinedNames { get; set; }

        /// <summary>
        /// When true, checks the output package's relationships, worksheets and cell references before publication
        /// and throws if the structure is invalid.
        /// </summary>
        public bool Validate { get; set; }

        /// <summary>
        /// When true, performs a safety preflight on all worksheets before saving, removing empty containers
        /// (e.g., empty Hyperlinks/MergeCells), dropping orphaned drawing/header-footer references, and cleaning
        /// up invalid table references. This can prevent rare "Repaired Records" notices in Excel.
        /// </summary>
        public bool SafePreflight { get; set; }

        /// <summary>
        /// When true, disables direct fast package writers and always uses the standard save finalization path.
        /// </summary>
        public bool DisableFastPackageWriter { get; set; }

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

        /// <summary>
        /// Controls saves of workbooks projected from legacy XLS files when known legacy-only
        /// content cannot be represented by the selected output format. The default blocks the save.
        /// </summary>
        public bool AllowLoss { get; set; }
        internal OfficeConversionLossPolicy LossPolicy {
            get => AllowLoss ? OfficeConversionLossPolicy.Allow : OfficeConversionLossPolicy.Block;
            set => AllowLoss = value == OfficeConversionLossPolicy.Allow;
        }

        /// <summary>
        /// Gets or sets how save operations handle digital-signature metadata. The safe default blocks
        /// package rewriting; removing or preserving invalidated markup must be selected explicitly.
        /// </summary>
        public OfficeSignatureMutationPolicy SignatureMutationPolicy { get; set; } =
            OfficeSignatureMutationPolicy.BlockSave;

        /// <summary>Returns a fresh options instance with the default save policy.</summary>
        public static ExcelSaveOptions Default => new ExcelSaveOptions();

        internal ExcelSaveOptions WithLossPolicy(OfficeConversionLossPolicy lossPolicy) {
            if (MaxInMemoryPackageBytes.HasValue && MaxInMemoryPackageBytes.Value <= 0) {
                throw new ArgumentOutOfRangeException(nameof(MaxInMemoryPackageBytes));
            }
            if (MaxTemporaryPackageBytes.HasValue && MaxTemporaryPackageBytes.Value <= 0) {
                throw new ArgumentOutOfRangeException(nameof(MaxTemporaryPackageBytes));
            }
            return new ExcelSaveOptions {
                Format = Format,
                _password = _password,
                _passwordSpecified = _passwordSpecified,
                MaxInMemoryPackageBytes = MaxInMemoryPackageBytes,
                MaxTemporaryPackageBytes = MaxTemporaryPackageBytes,
                SafeRepairDefinedNames = SafeRepairDefinedNames,
                Validate = Validate,
                SafePreflight = SafePreflight,
                DisableFastPackageWriter = DisableFastPackageWriter,
                XlsbUseSharedStrings = XlsbUseSharedStrings,
                EvaluateFormulasBeforeSave = EvaluateFormulasBeforeSave,
                ClearCachedFormulaResultsBeforeSave = ClearCachedFormulaResultsBeforeSave,
                MarkFormulasDirtyBeforeSave = MarkFormulasDirtyBeforeSave,
                ForceFullCalculationOnOpen = ForceFullCalculationOnOpen,
                StrictOpenXml = StrictOpenXml,
                LossPolicy = lossPolicy,
                SignatureMutationPolicy = SignatureMutationPolicy
            };
        }
    }
}
