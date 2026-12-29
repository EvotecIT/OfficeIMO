namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private string? ResolveRichValueError(ExcelGridCell cell, string? fallback) =>
            ResolveRichValueError(cell.ValueType == ExcelCellValueType.Error, cell.ValueMetadataIndex, fallback);

        private string? ResolveRichValueError(bool isError, uint? valueMetadataIndex, string? fallback) =>
            fallback == null || !isError || !valueMetadataIndex.HasValue ? fallback
                : _excelDocument.GetRichValueErrors().Resolve(valueMetadataIndex.Value, fallback);
    }
}
