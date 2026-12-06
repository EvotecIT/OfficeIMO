namespace OfficeIMO.Excel;

public partial class ExcelSheet {
    /// <summary>Completes the required style tables for a converter that is about to apply styles.</summary>
    internal void PrepareCellStyleTables() =>
        _excelDocument.EditCellStyles(styles => {
            styles.EnsureStylePrimitives();
            return true;
        });

    // Materialize the workbook while the write lock is held, before another thread can try to record a cell edit
    // against the deferred package.
    private void MaterializeWorkbookForEdit() => _ = OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(_excelDocument);

    /// <summary>Applies a range edit within one write lock.</summary>
    internal void RangeEdit(Action edit) {
        WriteLockConditional(() => {
            MaterializeWorkbookForEdit();
            edit();
        });
    }
}
