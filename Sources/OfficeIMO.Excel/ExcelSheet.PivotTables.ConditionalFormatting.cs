
namespace OfficeIMO.Excel {
    // Represents an Excel worksheet.
    public partial class ExcelSheet {
        /// <summary>
        /// Resolves the output range for a pivot table on this worksheet.
        /// </summary>
        public string GetPivotTableRange(string pivotTableName, ExcelPivotRangeTarget target = ExcelPivotRangeTarget.WholeTable) {
            ArgumentException.ThrowIfNullOrWhiteSpace(pivotTableName);

            ExcelPivotTableInfo? pivot = GetPivotTables()
                .FirstOrDefault(item => string.Equals(item.Name, pivotTableName, StringComparison.OrdinalIgnoreCase));

            if (pivot == null) {
                throw new InvalidOperationException($"Pivot table '{pivotTableName}' was not found on worksheet '{Name}'.");
            }
            if (string.IsNullOrWhiteSpace(pivot.Location)) {
                throw new InvalidOperationException($"Pivot table '{pivotTableName}' does not expose an output range.");
            }

            return target == ExcelPivotRangeTarget.DataBody
                ? ResolvePivotDataBodyRange(pivot.Location!, _excelDocument.FindPivotTablePartRef(pivot).ReadPivotXml<PivotXml.PivotTableDefinition>()?.Location)
                : pivot.Location!;
        }

        private static string ResolvePivotDataBodyRange(string location, PivotXml.Location? offsets) {
            if (!ExcelA1.TryParseRange(location, out int r1, out int c1, out int r2, out int c2)) {
                return location;
            }

            int firstRow = (int)Math.Min(r2, r1 + (long)(offsets?.FirstDataRow ?? 1U));
            int firstColumn = (int)Math.Min(c2, c1 + (long)(offsets?.FirstDataColumn ?? 1U));
            return ExcelA1.CellReference(firstRow, firstColumn) + ":" + ExcelA1.CellReference(r2, c2);
        }
    }
}
