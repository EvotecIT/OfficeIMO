namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Resolves the existing insertion contract's date format without materializing tabular cells.</summary>
        internal uint GetOrCreateDirectTabularDateStyle(bool useCellValueNumberFormats) =>
            useCellValueNumberFormats
                ? GetOrCreateBuiltInNumberFormatStyleIndex(0U, 14U)
                : _excelDocument.EditWorkbookStyles(styles => styles.DeriveCustomNumberFormat(0U, DataTableDateTimeNumberFormat));
    }
}
