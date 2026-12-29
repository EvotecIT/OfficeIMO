using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>The number of items a slicer lists for a field: its groups, or its distinct values.</summary>
        internal static int PivotFieldItemCount(PivotXml.CacheField field) =>
            field.FieldGroup?.GetFirstChild<PivotXml.GroupItems>()?.ChildElements.Count
                ?? field.SharedItems?.ChildElements.Count ?? 0;

        /// <summary>
        /// Describes the fields that OfficeIMO 4.0 and 4.1 marked as holding values of no kind, from the saved records or as
        /// not known.
        /// </summary>
        internal static void DescribeEarlierPivotFields(IReadOnlyList<PivotXml.CacheField> fields, PivotXml.PivotCacheRecords? records) {
            PivotXml.PivotCacheRecord[] rows = records?.Elements<PivotXml.PivotCacheRecord>().ToArray() ?? Array.Empty<PivotXml.PivotCacheRecord>();
            for (int index = 0; index < fields.Count; index++) {
                PivotXml.CacheField field = fields[index];
                if (field.DatabaseField == false || field.SharedItems is not {
                    ContainsNumber: false, ContainsDate: false, ContainsString: false, ContainsBlank: false } items || items.ChildElements.Any()) continue;
                int column = index;
                field.SharedItems = BuildSharedItems(new PivotFieldValues(rows.Select(row => row.ChildElements.ElementAt(column))
                    .Select(OriginalPivotMaterializationKey).Distinct().ToList()), null, appendItems: false);
            }
        }

        /// <summary>
        /// Lists the distinct values of a field in the pivot cache and in the pivot table, as a slicer or timeline needs
        /// for a field outside the pivot axes. Saved records then point at the listed values.
        /// </summary>
        internal static void ListPivotFieldItems(ExcelSheet? source, string? sourceRange, ExcelPartRef pivotPart, ExcelPartRef cachePart, int fieldIndex) {
            PivotXml.PivotCacheDefinition cache = cachePart.ReadPivotXml<PivotXml.PivotCacheDefinition>()!;
            PivotXml.CacheField[] fields = cache.CacheFields!.Elements<PivotXml.CacheField>().ToArray();
            PivotXml.CacheField field = fields[fieldIndex];
            if (field.DatabaseField != false && PivotFieldItemCount(field) == 0) {
                PivotXml.PivotCacheRecords? records = cachePart.FirstPartOfKind(ExcelPartKind.PivotCacheRecords)
                    .ReadPivotXml<PivotXml.PivotCacheRecords>();
                PivotXml.Element[] recordItems = records?.Elements<PivotXml.PivotCacheRecord>()
                    .Select(record => record.ChildElements.ElementAt(fieldIndex)).ToArray() ?? Array.Empty<PivotXml.Element>();
                PivotFieldValues values;
                if (recordItems.Length > 0) {
                    values = new PivotFieldValues(recordItems.Select(OriginalPivotMaterializationKey).Distinct().ToList());
                } else if (source != null && ExcelA1.TryParseRange((sourceRange ?? string.Empty).Replace("$", string.Empty),
                    out int firstRow, out int firstColumn, out int lastRow, out int lastColumn) && firstColumn + fieldIndex <= lastColumn) {
                    values = source.BuildPivotFieldValueMap(1, firstRow + 1, lastRow, firstColumn + fieldIndex,
                        new Dictionary<int, ExcelPivotGrouping>())[0];
                } else {
                    return;
                }

                field.SharedItems = BuildSharedItems(values, null);
                if (recordItems.Length > 0) {
                    var lookup = BuildPivotRecordSharedItemLookups(new[] { values }, null)[0];
                    foreach (PivotXml.Element item in recordItems)
                        item.Node.ReplaceWith(CreatePivotCacheRecordItem(OriginalPivotMaterializationKey(item), lookup).Node);
                    records!.Save();
                }
                cache.Save();
            }

            PivotXml.PivotTableDefinition table = pivotPart.ReadPivotXml<PivotXml.PivotTableDefinition>()!;
            PivotXml.PivotField? pivotField = table.PivotFields?.Elements<PivotXml.PivotField>().ElementAtOrDefault(fieldIndex);
            if (pivotField == null || pivotField.Items != null || PivotFieldItemCount(field) == 0) return;
            EnsurePivotFieldItems(pivotField, field);
            table.Save();
        }
    }
}
