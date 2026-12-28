namespace OfficeIMO.Excel {
    /// <summary>
    /// The models formulas calculate over. A workbook that has not opened its package calculates over its own
    /// worksheet XML, with the recorded changes applied; its results are recorded for the owned save. A workbook with
    /// cell metadata (dynamic arrays and rich values), or one whose markup the owned reader leaves to the model, opens
    /// its package and calculates over the package model.
    /// </summary>
    public partial class ExcelDocument {
        private ExcelXmlFormulaWorkbookModel? _xmlFormulaWorkbook;

        /// <summary>The workbook as formulas see it.</summary>
        internal ExcelFormulaWorkbookModel FormulaWorkbookModel =>
            (ExcelFormulaWorkbookModel?)TryGetXmlFormulaWorkbook() ?? PackageFormulaWorkbookModel;

        /// <summary>Whether the workbook has a cell metadata part, which dynamic arrays and rich values need.</summary>
        internal bool HasCellMetadataPart => FormulaWorkbookModel.HasCellMetadata;

        /// <summary>The workbook read from its own XML, or null when it calculates over the model.</summary>
        private ExcelXmlFormulaWorkbookModel? TryGetXmlFormulaWorkbook() {
            ExcelDeferredWorkbook? workbook = _deferredWorkbook;
            byte[]? bytes = _deferredPackageBytes;
            if (workbook == null || bytes == null) return null;
            ExcelXmlFormulaWorkbookModel? model = _xmlFormulaWorkbook;
            if (model != null && ReferenceEquals(model.PackageBytes, bytes) && ReferenceEquals(model.Workbook, workbook)) return model;
            if (WorkbookHasCellMetadata(workbook)) return null;
            model = new ExcelXmlFormulaWorkbookModel(this, workbook, bytes);
            if (!model.TryReadParts()) return null;
            return _xmlFormulaWorkbook = model;
        }

        /// <summary>The sheet as formulas see it.</summary>
        internal ExcelFormulaSheetModel GetFormulaSheetModel(ExcelSheet sheet) {
            if (sheet.DeferredEntry is { } entry && TryGetXmlFormulaWorkbook() is { } workbook) {
                // Every formula operand asks for the model, so the usual answer takes no lock.
                if (entry.FormulaModel is ExcelXmlFormulaSheetModel current && ReferenceEquals(current.PackageBytes, workbook.PackageBytes)
                    && current.IsSynced) return current;
                lock (entry) {
                    if (entry.FormulaModel is ExcelXmlFormulaSheetModel model && ReferenceEquals(model.PackageBytes, workbook.PackageBytes)
                        && model.TrySync()) {
                        return model;
                    }
                    model = ExcelXmlFormulaSheetModel.TryRead(this, sheet, entry, workbook)!;
                    if (model != null && model.TrySync()) {
                        entry.FormulaModel = model;
                        return model;
                    }
                    entry.FormulaModel = null;
                }
                OpenDeferredPackage("Formulas on worksheet '" + entry.Name + "' need the model");
            }
            return sheet.GridFormulaModel;
        }

        /// <summary>A handle to the worksheet with the name, from the model formulas read the workbook through.</summary>
        internal ExcelSheet? FindSheetForFormulas(string name) {
            ExcelFormulaWorkbookModel workbook = FormulaWorkbookModel;
            foreach (ExcelFormulaSheetEntry entry in workbook.SheetEntries()) {
                if (entry.IsWorksheet && string.Equals(entry.Name, name, StringComparison.OrdinalIgnoreCase)) return workbook.CreateSheet(entry);
            }
            return null;
        }

        /// <summary>
        /// Records a calculated result for the owned save; false when the workbook has opened its package and the
        /// result goes to the model instead. Consecutive results for one cell keep the latest.
        /// </summary>
        internal bool RecordDeferredFormulaResult(ExcelSheet sheet, ExcelDeferredSheet entry, ExcelXmlFormulaCellRecord cell,
            ExcelXmlFormulaChange change, out ExcelDeferredCellStore store, out int countBefore, out int countAfter) {
            int row = cell.Row, column = cell.Column;
            lock (_deferredEditsGate) {
                store = null!;
                countBefore = countAfter = 0;
                if (_deferredWorkbook == null || !ReferenceEquals(sheet.DeferredEntry, entry)) return false;
                ExcelDeferredCellStore? cells = entry.Cells;
                if (cells == null) {
                    entry.Cells = cells = new ExcelDeferredCellStore();
                    _deferredEditedSheets.Add(sheet);
                }
                countBefore = cells.Count;
                bool replaces = countBefore > 0 && cells[countBefore - 1] is { Kind: ExcelDeferredCellKind.FormulaResult } last
                    && last.Row == row && last.Column == column;
                // The flag usually follows the value of the same cell, whose text is spelled already.
                string? text = replaces && change == ExcelXmlFormulaChange.Calculate
                    ? cells[countBefore - 1].FormulaResultText : cell.Value;
                ExcelDeferredCellEdit edit = ExcelDeferredCellEdit.FormulaResult(row, column, text, cell.Type,
                    cell.HasFormula ? cell.Calculate : null);
                if (replaces) {
                    // Replacing the latest change leaves every earlier one where it was.
                    cells[countBefore - 1] = edit;
                    countBefore--;
                } else {
                    cells.Add(edit);
                }
                countAfter = cells.Count;
                store = cells;
                _deferredEditsVersion++;
            }
            if (!_packageDirty) MarkPackageDirty();
            return true;
        }
    }
}
