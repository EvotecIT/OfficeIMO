namespace OfficeIMO.Excel.PivotXml;

internal static class PivotRefreshValidation {
    internal static void ValidateRefresh(this PivotCacheDefinition cache, PivotCacheRecords records) {
        if (cache.CacheSource?.WorksheetSource?.Reference == null || cache.Id == null
            || cache.CacheFields is not { } fields || fields.Count is uint fieldCount && fieldCount != (uint)fields.Elements<CacheField>().Count()
            || records.Count != (uint)records.Elements<PivotCacheRecord>().Count()
            || records.Count != cache.RecordCount) {
            throw new InvalidOperationException("Generated pivot metadata is invalid: the cache source, fields or record count is inconsistent.");
        }
    }

    internal static void ValidateRefresh(this PivotTableDefinition table) {
        if (string.IsNullOrEmpty(table.Name) || !ExcelA1.TryParseRange(table.Location?.Reference ?? "",
                out _, out _, out _, out _)
            || table.PivotFields is not { } fields || fields.Count is uint fieldCount && fieldCount != (uint)fields.Elements<PivotField>().Count()
            || table.DataFields is not { } measures || measures.Count is uint measureCount && measureCount != (uint)measures.Elements<DataField>().Count()) {
            throw new InvalidOperationException("Generated pivot metadata is invalid: the table location or field count is inconsistent.");
        }
    }
}
