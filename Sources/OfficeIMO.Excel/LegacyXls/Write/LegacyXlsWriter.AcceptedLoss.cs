namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        /// <summary>
        /// Leaves out content BIFF8 can't hold while a save collects its loss, and throws otherwise. Callers that only
        /// probe whether the writer can encode a workbook run without a collecting save, so they keep the exception.
        /// </summary>
        /// <param name="code">Stable code of the kind of content left out.</param>
        /// <param name="sheet">The worksheet the content belongs to, or null for workbook content.</param>
        /// <param name="message">What can't be written, in a sentence.</param>
        /// <param name="cell">The cell or range left out, such as B2, for cell-level loss.</param>
        internal static void OmitOrRefuse(string code, ExcelSheet? sheet, string message, string? cell = null) {
            ExcelBinaryWriteLoss loss = ExcelBinaryWriteLoss.Current ?? throw new NotSupportedException(message);
            loss.Omit(code, sheet, message, cell);
        }

        /// <summary>Records content written in a simpler form while a save collects its loss, and throws otherwise.</summary>
        internal static void ApproximateOrRefuse(string code, ExcelSheet? sheet, string message) {
            ExcelBinaryWriteLoss loss = ExcelBinaryWriteLoss.Current ?? throw new NotSupportedException(message);
            loss.Approximate(code, sheet, message);
        }

        /// <summary>Whether the save in progress left this kind of content out of the worksheet, or out of the workbook when <paramref name="sheet"/> is null.</summary>
        internal static bool Omits(ExcelSheet? sheet, string code) => ExcelBinaryWriteLoss.Current?.Omits(code, sheet) == true;

        /// <summary>Whether the save in progress has left out or simplified anything so far.</summary>
        internal static bool HasOmissions => ExcelBinaryWriteLoss.Current?.HasFindings == true;
    }
}
