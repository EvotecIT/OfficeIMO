namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Leaves out content a native XLSB save can't encode while the save collects its loss (<see cref="ExcelBinaryWriteLoss"/>).
    /// Without a collecting save, such as when a caller only probes whether the writer can encode a workbook, the writers
    /// keep throwing <see cref="NotSupportedException"/>.
    /// </summary>
    internal static class XlsbWriteLoss {
        internal static bool Collecting => ExcelBinaryWriteLoss.Current != null;

        /// <summary>Records the loss when a save collects it, and throws otherwise.</summary>
        /// <param name="code">Stable code of the kind of content left out.</param>
        /// <param name="sheet">The worksheet it belongs to, or null for workbook content.</param>
        /// <param name="message">What can't be written, in a sentence.</param>
        /// <param name="cell">The cell or range left out, such as B2, for cell-level loss.</param>
        internal static void OmitOrRefuse(string code, ExcelSheet? sheet, string message, string? cell = null) {
            ExcelBinaryWriteLoss loss = ExcelBinaryWriteLoss.Current ?? throw new NotSupportedException(message);
            loss.Omit(code, sheet, message, cell);
        }

        /// <summary>Whether the save in progress left this kind of content out of the worksheet, or out of the workbook when <paramref name="sheet"/> is null.</summary>
        internal static bool Omits(ExcelSheet? sheet, string code) => ExcelBinaryWriteLoss.Current?.Omits(code, sheet) == true;

        /// <summary>
        /// Runs one self-contained part of the write. When it meets content it can't encode during a collecting save, the
        /// loss is recorded under <paramref name="code"/> and false tells the caller to leave that part out.
        /// </summary>
        internal static bool TryWrite(string code, ExcelSheet? sheet, Action write, string? cell = null) {
            ExcelBinaryWriteLoss? loss = ExcelBinaryWriteLoss.Current;
            if (loss == null) {
                write();
                return true;
            }
            try {
                write();
                return true;
            } catch (NotSupportedException exception) {
                loss.Omit(code, sheet, exception.Message, cell);
                return false;
            }
        }

        /// <summary>Stable codes of the kinds of content a native XLSB save can leave out.</summary>
        internal static class Codes {
            internal const string WorkbookElement = "xlsb-write-workbook-element";
            internal const string WorkbookView = "xlsb-write-workbook-view";
            internal const string WorkbookProtection = "xlsb-write-workbook-protection";
            internal const string WriteReservation = "xlsb-write-write-reservation";
            internal const string DefinedName = "xlsb-write-defined-name";
            internal const string Calculation = "xlsb-write-calculation";
            internal const string WorkbookProperty = "xlsb-write-workbook-property";
            internal const string PackagePart = "xlsb-write-package-part";
            internal const string ExternalLink = "xlsb-write-external-link";
            internal const string ThreadedComment = "xlsb-write-threaded-comment";
            internal const string Style = "xlsb-write-style";
            internal const string NumberFormat = "xlsb-write-number-format";
            internal const string StyleExtension = "xlsb-write-style-extension";
            internal const string WorksheetPart = "xlsb-write-worksheet-part";
            internal const string WorksheetElement = "xlsb-write-worksheet-element";
            internal const string Formula = "xlsb-write-formula";
            internal const string ArrayFormula = "xlsb-write-array-formula";
            internal const string CellValue = "xlsb-write-cell-value";
            internal const string Layout = "xlsb-write-layout";
            internal const string Hyperlink = "xlsb-write-hyperlink";
            internal const string SheetProperties = "xlsb-write-sheet-properties";
            internal const string SheetProtection = "xlsb-write-sheet-protection";
            internal const string AllowedEditRange = "xlsb-write-allowed-edit-range";
            internal const string AutoFilter = "xlsb-write-auto-filter";
            internal const string SortState = "xlsb-write-sort-state";
            internal const string PrintSettings = "xlsb-write-print-settings";
            internal const string ConditionalFormatting = "xlsb-write-conditional-formatting";
            internal const string PageBreak = "xlsb-write-page-break";
            internal const string IgnoredError = "xlsb-write-ignored-error";
            internal const string Scenario = "xlsb-write-scenario";
            internal const string DataConsolidation = "xlsb-write-data-consolidation";
            internal const string CellWatch = "xlsb-write-cell-watch";
            internal const string DataValidation = "xlsb-write-data-validation";
            internal const string Drawing = "xlsb-write-drawing";
            internal const string Comment = "xlsb-write-comment";
            internal const string Table = "xlsb-write-table";
            internal const string PivotTable = "xlsb-write-pivot-table";
            internal const string Sparkline = "xlsb-write-sparkline";
            internal const string Slicer = "xlsb-write-slicer";
        }
    }
}
