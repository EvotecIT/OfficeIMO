using OfficeIMO.Excel.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private IEnumerable<string> ReadFormulaMergedRanges() {
                foreach (MergeCell merge in WorksheetRoot.Elements<MergeCells>().SelectMany(m => m.Elements<MergeCell>()))
                    yield return merge.Reference?.Value ?? string.Empty;
            }

        private IReadOnlyList<ExcelFormulaTable> ReadAttachedFormulaTables() {
                if (!HasTableDefinitions) return Array.Empty<ExcelFormulaTable>();
                return _worksheetPart.TableDefinitionParts.Select(part => part.Table).OfType<Table>().Select(ToFormulaTable).ToList();
            }

        private bool HasFormulaPivotTables => _worksheetPart.PivotTableParts.Any();

        internal static void ValidateCellMetadataPart(CellMetadataPart part) => ValidateInCellImageMetadataPart(ExcelPartRef.FromSdk(part), "Cell metadata");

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
