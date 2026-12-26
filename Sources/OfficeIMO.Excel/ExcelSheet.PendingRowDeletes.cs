using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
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
                if (pending.ViewMetadataWaits) ResetStructuralMutationCaches();
                else RemapRowDeletionMetadata(firstRow, count);
                return true;
            }

            if (!CanDeferRowDeletions()) return false;
            PreflightRowDeletion(firstRow, count);
            NormalizeImplicitRowIndices(GetOrCreateSheetData()!);
            bool viewMetadataWaits = RowDeletionMovesOnlyViewMetadata();
            using (_excelDocument.BeginPendingRowDeletes(this, firstRow, count, viewMetadataWaits)) {
                if (viewMetadataWaits) ResetStructuralMutationCaches();
                else RemapRowDeletionMetadata(firstRow, count);
            }
            return true;
        }

        /// <summary>
        /// Whether a row deletion on this sheet can move nothing but the sheet's dimension and views: the workbook has no
        /// defined names or published items, no worksheet carries settings beyond the plain ones, and the workbook holds no
        /// part beyond its worksheets, styles, shared strings, theme and calculation chain. The deferral checks have ruled
        /// out drawings, tables, pivots, connections and chart sheets. Reading any of it applies the pending deletions
        /// first, so the dimension and views then move once for all of them.
        /// </summary>
        private bool RowDeletionMovesOnlyViewMetadata() {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            foreach (OfficeXmlNode child in workbook.Root.Children()) {
                if (child.NamespaceId != spreadsheet) return false;
                switch (child.LocalName) {
                    case "fileVersion":
                    case "fileSharing":
                    case "workbookPr":
                    case "workbookProtection":
                    case "bookViews":
                    case "sheets":
                    case "calcPr":
                        break;
                    case "definedNames":
                        if (child.FirstChild.Exists) return false;
                        break;
                    default:
                        return false;
                }
            }

            ExcelPartRef edited = ExcelPartRef.WorksheetForMetadata(this);
            foreach ((_, ExcelPartRef part) in workbook.Parts) {
                switch (part.Kind) {
                    case ExcelPartKind.WorkbookStyles:
                    case ExcelPartKind.SharedStrings:
                    case ExcelPartKind.Theme:
                    case ExcelPartKind.CalculationChain:
                        continue;
                    case ExcelPartKind.Worksheet:
                        break;
                    default:
                        return false;
                }

                bool isEdited = part == edited;
                OfficeXmlNode worksheet = isEdited ? WorksheetMetadataRoot : _excelDocument.GetWorksheetForPart(part).WorksheetMetadataRoot;
                foreach (OfficeXmlNode child in worksheet.Children()) {
                    if (child.NamespaceId != spreadsheet
                        || child.LocalName is not ("sheetPr" or "dimension" or "sheetViews" or "sheetFormatPr" or "cols" or "sheetData"
                            or "pageMargins" or "pageSetup" or "printOptions" or "headerFooter" or "tableParts")) return false;
                }
                if (!isEdited) continue;
                foreach ((_, ExcelPartRef related) in part.Parts) {
                    if (related.Kind != ExcelPartKind.PrinterSettings) return false;
                }
            }
            return true;
        }

        /// <summary>Moves the dimension and views as each pending deletion, in the order they were made, would have.</summary>
        private void RemapPendingRowDeletionViewMetadata(ExcelDocument.PendingRowDeletes pending) {
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            // Moving a view only rewrites its attributes, so the views are found once. A deletion can remove the
            // dimension, so it is looked up again for each deletion, as the deletions made one at a time would.
            List<OfficeXmlNode> views = WorksheetViewReferenceNodes(worksheet).ToList();
            foreach ((int firstRow, int count) in pending.Operations) {
                int lastRow = firstRow + count - 1;
                RemapShiftedMetadataReference(worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "dimension"), "ref", firstRow, -count, lastRow);
                foreach (OfficeXmlNode view in views) {
                    if (view.LocalName == "selection") RemapShiftedSelection(view, firstRow, -count, lastRow);
                    else RemapShiftedViewTopLeftCell(view, firstRow, -count, lastRow);
                }
            }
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
        /// and nothing else may hold references into the grid: drawings, charts or connections.
        /// </summary>
        private bool CanDeferRowDeletions() {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            if (workbook.FirstPartOfKind(ExcelPartKind.Chartsheet).Exists
                || workbook.FirstPartOfKind(ExcelPartKind.DialogSheet).Exists
                || workbook.FirstPartOfKind(ExcelPartKind.PivotCacheDefinition).Exists
                || workbook.FirstPartOfKind(ExcelPartKind.Connections).Exists) {
                return false;
            }

            foreach (OfficeXmlNode child in WorksheetMetadataRoot.Children()) {
                if (child.NamespaceId != OfficeXmlNamespaces.SpreadsheetML
                    || child.LocalName is not ("sheetPr" or "dimension" or "sheetViews" or "sheetFormatPr"
                        or "cols" or "sheetData" or "pageMargins" or "pageSetup" or "printOptions" or "headerFooter" or "tableParts")) return false;
            }

            ExcelPartRef edited = ExcelPartRef.WorksheetForMetadata(this);
            foreach (ExcelPartRef part in workbook.PartsOfKind(ExcelPartKind.Worksheet)) {
                if (part.Drawings.Exists || part.FirstPartOfKind(ExcelPartKind.Table).Exists
                    || part.FirstPartOfKind(ExcelPartKind.Pivot).Exists) return false;
                bool isEdited = part == edited;
                ExcelWorksheetGrid grid = isEdited ? GetOrCreateSheetData() : _excelDocument.GetWorksheetGridForPendingRowDelete(part);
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
            _excelDocument.NoteMovedXlsbCells(this);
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

            if (pending.ViewMetadataWaits) RemapPendingRowDeletionViewMetadata(pending);
            InvalidateStructuralFormulaResults();
            ResetStructuralMutationCaches();
        }
    }

    public partial class ExcelDocument {
        internal ExcelWorksheetGrid GetWorksheetGridForPendingRowDelete(ExcelPartRef part) =>
            GetWorksheetForPart(part).GetOrCreateSheetData();
    }
}
