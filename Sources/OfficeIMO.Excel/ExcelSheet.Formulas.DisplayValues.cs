namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Evaluates formula cells in a range that carry no cached result, without writing
        /// anything back to the worksheet. Renderers use this to show what a spreadsheet
        /// application would show after recalculation instead of the formula text.
        /// </summary>
        /// <returns>Calculated display values keyed by one-based row and column, plus the
        /// references of formulas the lightweight engine could not evaluate.</returns>
        internal (IReadOnlyDictionary<(int Row, int Column), object?> Values, IReadOnlyList<string> Unsupported) EvaluateUncachedFormulaDisplayValues(
            int firstRow, int firstColumn, int lastRow, int lastColumn) => EvaluateUncachedFormulaDisplayValues(new[] { (firstRow, firstColumn, lastRow, lastColumn) });

        /// <summary>Evaluates the formula cells without a cached result in any of the ranges, each once.</summary>
        internal (IReadOnlyDictionary<(int Row, int Column), object?> Values, IReadOnlyList<string> Unsupported) EvaluateUncachedFormulaDisplayValues(
            IReadOnlyList<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)> ranges) {
            var values = new Dictionary<(int Row, int Column), object?>();
            var unsupported = new List<string>();
            EvaluateUncachedFormulaCells(ranges, writeCache: false, (row, column, reference, cell, result) => {
                if (result == null) {
                    values[(row, column)] = null;
                    unsupported.Add(reference);
                    return;
                }

                FormulaArgumentValue value = result.Value;
                values[(row, column)] = value.IsError ? value.Text
                    : value.IsBoolean ? value.Number.GetValueOrDefault() != 0D
                    : value.Number.HasValue ? value.Number.Value
                    : value.Text;
            });
            return (values, unsupported);
        }

        /// <summary>
        /// Marks an imported formula as having no result. XLS and XLSB have no way to leave a result out: such a formula has an
        /// empty text and a flag that asks for the calculation. The cell gets an empty value without a type, which moves with it.
        /// </summary>
        internal void ClearImportedFormulaResult(int row, int column) {
            if (TryGetExistingCell(row, column) is not { CellFormula: not null } cell) return;
            cell.ValueType = null;
            cell.ValueText = string.Empty;
        }

        /// <summary>Calculates uncached formulas in a range and stores their results as cached values.</summary>
        private void CacheUncachedFormulaResults(int firstRow, int firstColumn, int lastRow, int lastColumn) =>
            EvaluateUncachedFormulaCells(new[] { (firstRow, firstColumn, lastRow, lastColumn) }, writeCache: true, (_, _, _, _, _) => { });

        private void EvaluateUncachedFormulaCells(
            IReadOnlyList<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)> ranges,
            bool writeCache,
            Action<int, int, string, ExcelFormulaCell, FormulaArgumentValue?> visit) {
            MaterializePendingDirectCellValues();
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                var candidates = new List<(ExcelFormulaCell Cell, int Row, int Column, string Reference)>();
                foreach (ExcelFormulaCell cell in EnumerateFormulaCells()) {
                    if (cell.HasInlineString) continue;
                    // An empty text is a result. An empty value of any other type is none.
                    if (cell.HasValue && (writeCache || !string.IsNullOrEmpty(cell.ValueText)
                        || cell.ValueType is ExcelCellValueType.String or ExcelCellValueType.SharedString)) continue;
                    string? reference = cell.Reference;
                    if (reference == null || !TryParseCellReference(reference, out int row, out int column) ||
                        !ranges.Any(range => row >= range.FirstRow && row <= range.LastRow && column >= range.FirstColumn && column <= range.LastColumn)) {
                        continue;
                    }

                    candidates.Add((cell, row, column, reference));
                }

                if (candidates.Count == 0) return;

                var context = new FormulaCalculationContext();
                var previousCache = _formulaEvaluationCache;
                var previousStack = _formulaEvaluationStack;
                var previousDepthFrames = _formulaEvaluationDepthFrames;
                var previousGuardState = _formulaEvaluationGuardState;
                var previousSharedDefinitions = _formulaEvaluationSharedDefinitions;
                var previousSharedDefinitionsBySheet = _formulaEvaluationSharedDefinitionsBySheet;
                _formulaEvaluationCache = context.Cache;
                _formulaEvaluationStack = context.Stack;
                _formulaEvaluationDepthFrames = context.DepthFrames;
                _formulaEvaluationGuardState = context.GuardState;
                _formulaEvaluationSharedDefinitions = BuildSharedFormulaDefinitions();
                _formulaEvaluationSharedDefinitionsBySheet = new Dictionary<string, IReadOnlyDictionary<uint, SharedFormulaDefinition>>(
                    StringComparer.OrdinalIgnoreCase) {
                    [Name] = _formulaEvaluationSharedDefinitions
                };
                bool changed = false;
                try {
                    foreach ((ExcelFormulaCell cell, int row, int column, string reference) in candidates) {
                        _formulaEvaluationGuardState.DependencyGuardBlocked = false;
                        if (!TryEvaluateFormulaCellValue(cell, out FormulaArgumentValue result) ||
                            result.IsUnresolvedFormula || !result.HasValue) {
                            visit(row, column, reference, cell, null);
                            continue;
                        }

                        if (writeCache) {
                            SetFormulaCachedValue(cell, result);
                            MarkCalculated(cell, _formulaEvaluationSharedDefinitions);
                            changed = true;
                        }

                        visit(row, column, reference, cell, result);
                    }
                } finally {
                    _formulaEvaluationCache = previousCache;
                    _formulaEvaluationStack = previousStack;
                    _formulaEvaluationDepthFrames = previousDepthFrames;
                    _formulaEvaluationGuardState = previousGuardState;
                    _formulaEvaluationSharedDefinitions = previousSharedDefinitions;
                    _formulaEvaluationSharedDefinitionsBySheet = previousSharedDefinitionsBySheet;
                }

                if (changed) {
                    _hasWorksheetMutations = true;
                    MarkRequiresSavePreparation();
                    ClearCellTextSharedStringCache();
                }
            });
        }
    }
}
