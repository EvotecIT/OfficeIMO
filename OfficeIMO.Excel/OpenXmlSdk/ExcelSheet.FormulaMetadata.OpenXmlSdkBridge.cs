using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Reads a value of the saved pivot table whose location overlaps the range.</summary>
        internal ExcelPivotDataLookup ReadSavedPivotDataAt(int top, int left, int bottom, int right, string dataField,
            Dictionary<string, object?> criteria, out ExcelCellData value) {
            value = null!;
            PivotTablePart? selected = null;
            foreach (var part in _worksheetPart.PivotTableParts) {
                if (!ExcelA1.TryParseRange(part.ReadPivotTableDefinitionXml()?.Location?.Reference ?? "", out int r1, out int c1, out int r2, out int c2)
                    || top > r2 || bottom < r1 || left > c2 || right < c1) continue;
                if (selected != null) return ExcelPivotDataLookup.NotFound;
                selected = part;
            }
            if (selected == null) return ExcelPivotDataLookup.NotFound;
            try {
                value = ReadSavedPivotData(selected, dataField, criteria);
            } catch (NotSupportedException) {
                return ExcelPivotDataLookup.Unsupported;
            }
            return ExcelPivotDataLookup.Found;
        }

        private IEnumerable<string> ReadFormulaMergedRanges() {
                foreach (MergeCell merge in WorksheetRoot.Elements<MergeCells>().SelectMany(m => m.Elements<MergeCell>()))
                    yield return merge.Reference?.Value ?? string.Empty;
            }

        private IReadOnlyList<ExcelFormulaTable> ReadAttachedFormulaTables() {
                if (!HasTableDefinitions) return Array.Empty<ExcelFormulaTable>();
                return _worksheetPart.TableDefinitionParts.Select(part => part.Table).OfType<Table>().Select(ToFormulaTable).ToList();
            }

        private bool HasFormulaPivotTables => _worksheetPart.PivotTableParts.Any();

        internal static void ValidateCellMetadataPart(CellMetadataPart part) => ValidateInCellImageMetadataPart(part, "Cell metadata");

        internal bool SheetRequestsFullCalculationOnLoad =>
            WorksheetRoot.GetFirstChild<SheetCalculationProperties>()?.FullCalculationOnLoad?.Value == true;

        internal static ExcelFormulaTable ToFormulaTableForWorkbook(Table table) => ToFormulaTable(table);

        private static ExcelFormulaTable ToFormulaTable(Table table) => new ExcelFormulaTable(
            table.Name?.Value,
            table.DisplayName?.Value,
            table.Reference?.Value,
            table.HeaderRowCount?.Value ?? 1U,
            table.TotalsRowCount?.Value ?? 1U,
            table.TotalsRowShown?.Value == true,
            (table.TableColumns?.Elements<TableColumn>() ?? Enumerable.Empty<TableColumn>()).Select(column => column.Name?.Value).ToList());
    }
}
