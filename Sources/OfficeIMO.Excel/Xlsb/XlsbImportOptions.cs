namespace OfficeIMO.Excel.Xlsb {
    /// <summary>
    /// Controls resource limits and unsupported-content reporting while importing XLSB workbooks.
    /// </summary>
    internal sealed class XlsbImportOptions {
        internal XlsbImportOptions Snapshot() => (XlsbImportOptions)MemberwiseClone();

        /// <summary>
        /// Limits of a data reader. Raising its byte and cell limits also raises the ones it has no option for.
        /// </summary>
        internal static XlsbImportOptions ForReader(ExcelReaderOptions options, CancellationToken cancellationToken) {
            var limits = new XlsbImportOptions {
                MaxPackageBytes = options.MaxInputBytes,
                MaxWorksheets = options.MaxWorksheets,
                MaxCells = options.MaxXlsbCells,
                MaxLogicalRows = options.MaxXlsbLogicalRows,
                MaxSharedStrings = options.MaxSharedStringItems,
                MaxSharedStringItemCharacters = options.MaxSharedStringItemCharacters,
                MaxSharedStringCharacters = options.MaxSharedStringCharacters,
                ReportPreservedRecords = false,
                CancellationToken = cancellationToken
            };
            long records = 2L * options.MaxXlsbCells + options.MaxXlsbLogicalRows + options.MaxSharedStringItems;
            limits.MaxPartBytes = (int)Math.Min(int.MaxValue, Math.Max(limits.MaxPartBytes, options.MaxInputBytes));
            limits.MaxRecordCount = (int)Math.Min(int.MaxValue, Math.Max(limits.MaxRecordCount, records));
            return limits;
        }

        /// <summary>Package checks of a data reader. A larger input limit widens them; links are read in one linear pass.</summary>
        internal static OfficePackageSecurityOptions CreateReaderSecurity(ExcelReaderOptions options) {
            OfficePackageSecurityOptions security = OfficePackageSecurityOptions.SecureDefaults;
            security.MaxPackageBytes = Math.Max(security.MaxPackageBytes, options.MaxInputBytes);
            security.MaxPartUncompressedBytes = Math.Max(security.MaxPartUncompressedBytes, options.MaxInputBytes / 2);
            security.MaxTotalUncompressedBytes = Math.Max(security.MaxTotalUncompressedBytes, options.MaxInputBytes);
            security.MaxRelationships = new XlsbImportOptions().MaxHyperlinks;
            return security;
        }

        /// <summary>
        /// Options for reading back a package this library has just written. The package is in memory and holds what the
        /// open workbook holds, so its own size is the limit; one set for loading files must not stop the save.
        /// </summary>
        internal static XlsbImportOptions ForWrittenPackage(bool reportPreservedRecords = false, CancellationToken cancellationToken = default) => new() {
            MaxPartBytes = int.MaxValue,
            MaxPackageBytes = long.MaxValue,
            MaxRecordBytes = int.MaxValue,
            MaxRecordCount = int.MaxValue,
            MaxWorksheets = int.MaxValue,
            MaxCells = int.MaxValue,
            MaxLogicalRows = int.MaxValue,
            MaxRowDefinitions = int.MaxValue,
            MaxSharedStrings = int.MaxValue,
            MaxSharedStringItemCharacters = int.MaxValue,
            MaxSharedStringCharacters = long.MaxValue,
            MaxMergedRanges = int.MaxValue,
            MaxHyperlinks = int.MaxValue,
            MaxStringCharacters = int.MaxValue,
            MaxRelatedParts = int.MaxValue,
            ReportPreservedRecords = reportPreservedRecords,
            CancellationToken = cancellationToken
        };

        /// <summary>Gets or sets the largest accepted decompressed package part. The default is 128 MiB.</summary>
        public int MaxPartBytes { get; set; } = 128 * 1024 * 1024;

        /// <summary>Gets or sets the aggregate decompressed package budget. The default is 512 MiB.</summary>
        public long MaxPackageBytes { get; set; } = 512L * 1024 * 1024;

        /// <summary>Gets or sets the largest accepted BIFF12 record payload. The default is 64 MiB.</summary>
        public int MaxRecordBytes { get; set; } = 64 * 1024 * 1024;

        /// <summary>Gets or sets the aggregate BIFF12 record limit across one workbook import. The default is 8,000,000.</summary>
        public int MaxRecordCount { get; set; } = 8_000_000;

        /// <summary>Gets or sets the maximum number of worksheets accepted from one workbook.</summary>
        public int MaxWorksheets { get; set; } = 16_384;

        /// <summary>Gets or sets the maximum number of populated cells projected from one workbook.</summary>
        public int MaxCells { get; set; } = 4_000_000;

        /// <summary>Gets or sets the maximum logical rows emitted across one workbook data-reader operation.</summary>
        public int MaxLogicalRows { get; set; } = 1_048_576;

        /// <summary>Gets or sets the maximum number of row metadata definitions projected from one workbook. The default is 8,000,000, as for records.</summary>
        public int MaxRowDefinitions { get; set; } = 8_000_000;

        /// <summary>Gets or sets the maximum number of shared-string items accepted.</summary>
        public int MaxSharedStrings { get; set; } = 1_000_000;

        /// <summary>Gets or sets the maximum UTF-16 character length of one shared-string item.</summary>
        public int MaxSharedStringItemCharacters { get; set; } = 32_767;

        /// <summary>Gets or sets the aggregate UTF-16 character budget for the shared-string table.</summary>
        public long MaxSharedStringCharacters { get; set; } = 64L * 1024L * 1024L;

        /// <summary>Gets or sets the maximum number of merged ranges accepted from one workbook.</summary>
        public int MaxMergedRanges { get; set; } = 1_048_576;

        /// <summary>Gets or sets the maximum number of worksheet hyperlinks accepted from one workbook.</summary>
        public int MaxHyperlinks { get; set; } = 1_000_000;

        /// <summary>Gets or sets the maximum number of UTF-16 characters accepted in one BIFF12 string.</summary>
        public int MaxStringCharacters { get; set; } = 1_048_576;

        /// <summary>Gets or sets whether unknown records are listed in the import preservation report.</summary>
        public bool ReportPreservedRecords { get; set; } = true;

        /// <summary>Gets or sets the token observed while reading and projecting workbook records.</summary>
        public System.Threading.CancellationToken CancellationToken { get; set; }

        /// <summary>Gets or sets the largest chart/VBA related-part graph projected from one workbook.</summary>
        public int MaxRelatedParts { get; set; } = 100_000;

        /// <summary>Gets or sets the largest relationship depth projected from chart and VBA carriers.</summary>
        public int MaxRelationshipDepth { get; set; } = 64;

        internal void Validate() {
            CancellationToken.ThrowIfCancellationRequested();
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRelatedParts);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRelationshipDepth);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxPartBytes);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxPackageBytes);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRecordBytes);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRecordCount);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxWorksheets);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxCells);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxLogicalRows);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRowDefinitions);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxSharedStrings);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxSharedStringItemCharacters);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxSharedStringCharacters);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxMergedRanges);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxHyperlinks);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxStringCharacters);
        }
    }
}
