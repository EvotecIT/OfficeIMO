namespace OfficeIMO.Excel.LegacyXls {
    /// <summary>
    /// Controls legacy binary Excel import behavior.
    /// </summary>
    internal sealed class LegacyXlsImportOptions {
        /// <summary>
        /// Maximum size, in bytes, of the extracted workbook input stream.
        /// </summary>
        public int MaxInputBytes { get; set; } = DefaultMaxInputBytes;

        internal const int DefaultMaxInputBytes = 512 * 1024 * 1024;

        /// <summary>Maximum aggregate decoded OfficeArt image bytes retained during import.</summary>
        public int MaxDecodedImageBytes { get; set; } = DefaultMaxInputBytes;

        /// <summary>
        /// When true, unsupported legacy content is reported as warnings.
        /// </summary>
        public bool ReportUnsupportedContent { get; set; } = true;

        /// <summary>
        /// Preserves external-workbook relationships as active Open XML links. Disabled by default because
        /// opening the projected workbook may cause a spreadsheet client to contact an attacker-controlled target.
        /// </summary>
        public bool PreserveExternalWorkbookLinks { get; set; }

        /// <summary>
        /// Optional password used to decrypt password-to-open encrypted legacy XLS workbooks.
        /// </summary>
        public string? Password { get; set; }

        internal CancellationToken CancellationToken { get; set; }

        // The load option that set MaxInputBytes, named when the workbook exceeds it.
        internal string InputLimitName { get; set; } = nameof(MaxInputBytes);

        internal void Validate() {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxInputBytes);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDecodedImageBytes);
        }

    }
}
