using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Accepts a row deletion without touching the grid when no check can depend on which row it names.
        /// </summary>
        private bool TryDeferRowDeletion(int firstRow, int count) {
            ExcelDocument.PendingRowDeletes? pending = _excelDocument.CurrentPendingRowDeletes;
            if (pending != null) {
                pending.Add(firstRow, count);
                RemapRowDeletionMetadata(firstRow, count);
                return true;
            }

            if (!CanDeferRowDeletions()) return false;
            PreflightRowDeletion(firstRow, count);
            NormalizeImplicitRowIndices(GetOrCreateSheetData()!);
            using (_excelDocument.BeginPendingRowDeletes(this, firstRow, count)) {
                RemapRowDeletionMetadata(firstRow, count);
            }
            return true;
        }

        /// <summary>Metadata does not depend on the grid, so it moves at once and only cells and their formulas wait.</summary>
        private void RemapRowDeletionMetadata(int firstRow, int count) {
            int lastRow = firstRow + count - 1;
            RewriteWorkbookCellFormulaReferences(firstRow, -count, lastRow, includeCellFormulas: false);
            RemapDeletedRowMetadata(firstRow, lastRow, -count);
            ResetStructuralMutationCaches();
        }

        /// <summary>
        /// A deletion is row-independent only without tables, pivots, array, data-table or shared formulas,
        /// and nothing else may hold references into the grid: drawings, charts, connections or the exposed package.
        /// </summary>
        private bool CanDeferRowDeletions() {
            WorkbookPart workbookPart = WorkbookPartRoot;
            if (_excelDocument.IsOpenXmlDocumentExposed
                || workbookPart.ChartsheetParts.Any()
                || workbookPart.DialogsheetParts.Any()
                || workbookPart.PivotTableCacheDefinitionParts.Any()
                || workbookPart.ConnectionsPart != null) {
                return false;
            }

            foreach (OfficeXmlNode child in WorksheetMetadataRoot.Children()) {
                if (child.NamespaceId != OfficeXmlNamespaces.SpreadsheetML
                    || child.LocalName is not ("sheetPr" or "dimension" or "sheetViews" or "sheetFormatPr"
                        or "cols" or "sheetData" or "pageMargins" or "pageSetup" or "printOptions" or "headerFooter" or "tableParts")) return false;
            }

            WorksheetPart edited = _worksheetPart;
            foreach (WorksheetPart part in workbookPart.WorksheetParts) {
                if (part.DrawingsPart != null
                    || part.TableDefinitionParts.Any()
                    || part.PivotTableParts.Any()) return false;
                bool isEdited = ReferenceEquals(part, edited);
                ExcelWorksheetGrid grid = isEdited ? GetOrCreateSheetData() : _excelDocument.GetWorksheetForPart(part).GetOrCreateSheetData();
                foreach (var existing in ExcelWorksheetScan.CellFormulas(grid)) {
                    OfficeXmlNode formula = existing.Markup;
                    if (formula.Attribute("t") != null) return false;
                    if (!isEdited && formula.InnerText.IndexOf('!') >= 0) return false;
                }
            }
            return true;
        }

        /// <summary>Applies pending deletions in one pass; the result matches applying them one call at a time.</summary>
        internal void ApplyPendingRowDeletes(ExcelDocument.PendingRowDeletes pending) {
            using ExcelWorksheetScan.FormulaScope formulaScope = ExcelWorksheetScan.BeginFormulaScope();
            int[] deleted = pending.DeletedRows.ToArray();
            ExcelWorksheetGrid sheetData = GetOrCreateSheetData();
            int cursor = 0;
            foreach (ExcelGridRow row in sheetData.Rows.ToArray()) {
                int rowIndex = checked((int)row.RowIndex!.Value);
                while (cursor < deleted.Length && deleted[cursor] < rowIndex) cursor++;
                if (cursor < deleted.Length && deleted[cursor] == rowIndex) {
                    // Stored cells hold no value metadata, so a deleted row drops them without building their DOM form.
                    row.ClearCompactCells();
                    foreach (ExcelGridCell cell in row.Cells().ToList()) RemoveCellWithValueMetadataCleanup(cell);
                    row.Remove();
                } else if (cursor > 0) {
                    MoveRow(row, rowIndex - cursor);
                }
            }

            ExcelFormulaAxisShift shift = ExcelFormulaAxisShift.DeletedRows(deleted);
            foreach (ExcelGridFormula formula in ExcelWorksheetScan.CellFormulas(sheetData)) {
                string text = formula.Text ?? string.Empty;
                if (text.Length == 0) continue;
                if (!shift.TryRewrite(text, out string rewritten)) {
                    rewritten = text;
                    foreach ((int firstRow, int count) in pending.Operations) {
                        rewritten = RewriteDeletedFormulaReferences(rewritten, firstRow, firstRow + count - 1, -count, Name, rewriteUnqualifiedReferences: true);
                    }
                }
                if (!ReferenceEquals(rewritten, text)) formula.Text = rewritten;
            }

            InvalidateStructuralFormulaResults();
            ResetStructuralMutationCaches();
        }
    }
}
