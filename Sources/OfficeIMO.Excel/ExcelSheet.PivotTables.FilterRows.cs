using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>Which records of the source range a pivot table counts, in the order of the range and without its header row.</summary>
    internal sealed class ExcelPivotFilterRows {
        /// <summary>The records that hidden items and selected page items leave.</summary>
        internal bool[] WithoutFilters { get; set; } = Array.Empty<bool>();

        /// <summary>The records that the label, value and date filters leave as well; null when they differ between the values.</summary>
        internal bool[]? WithFilters { get; set; }
    }

    public partial class ExcelSheet {
        /// <summary>
        /// Applies the label, value and date filters of a pivot table to its source as a refresh would, without changing the workbook.
        /// Returns null when a filter follows today's date or a rule that <see cref="MaterializePivotTable(string, ExcelMutationPlanOptions, DateTime?, CancellationToken)"/> does not support.
        /// </summary>
        internal ExcelPivotFilterRows? ReadPivotFilterRows(string pivotTableName) => _excelDocument.ExecuteReadAfterMaterializing(() => {
            PivotXml.PivotTableDefinition? definition = FindPivotForMaterialization(pivotTableName) is { IsNone: false } part
                ? part.ReadPivotXml<PivotXml.PivotTableDefinition>() : null;
            PivotXml.PivotFilter[] filters = definition?.PivotFilters?.Elements<PivotXml.PivotFilter>().ToArray() ?? Array.Empty<PivotXml.PivotFilter>();
            if (filters.Length == 0 || filters.Any(IsMaterializedPivotRelativeDateFilter)) return null;
            var rows = new ExcelPivotFilterRows();
            try {
                PreparePivotMaterialization(pivotTableName, new ExcelMutationPlanOptions { MaxAffectedCells = MaximumPivotMaterializationCells },
                    MaximumPivotMaterializationCells, MaximumPivotMaterializationCells, Array.Empty<int>(), DateTime.Today, CancellationToken.None, rows);
            } catch (Exception exception) when (exception is NotSupportedException or InvalidOperationException) {
                return null;
            }
            return rows.WithFilters == null ? null : rows;
        });
    }
}
