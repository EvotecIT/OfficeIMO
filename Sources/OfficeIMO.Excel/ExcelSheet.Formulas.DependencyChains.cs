namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // Dependencies nest on the call stack up to this many cells; a longer chain continues from an explicit list.
        private const int MaximumNestedFormulaCells = 64;

        /// <summary>A formula cell whose evaluation has started, or that another one waits for.</summary>
        internal readonly struct PendingFormulaCell {
            internal PendingFormulaCell(ExcelSheet sheet, ExcelFormulaCell cell, long key,
                IReadOnlyDictionary<uint, SharedFormulaDefinition>? sharedDefinitions) {
                Sheet = sheet;
                Cell = cell;
                Key = key;
                SharedDefinitions = sharedDefinitions;
            }

            internal ExcelSheet Sheet { get; }
            internal ExcelFormulaCell Cell { get; }
            internal long Key { get; }
            internal IReadOnlyDictionary<uint, SharedFormulaDefinition>? SharedDefinitions { get; }
        }

        internal sealed partial class FormulaEvaluationGuardState {
            /// <summary>Formula cells being evaluated on the call stack, the outermost first.</summary>
            internal List<PendingFormulaCell> Nested { get; private set; } = new();
            /// <summary>The nested cells at the point where the chain grew too long, followed by the cell they wait for.</summary>
            internal List<PendingFormulaCell>? Suspended { get; set; }
            /// <summary>
            /// Cells that could not be calculated, with whether a dependency guard stopped them and how many cells were
            /// being evaluated above them. A chain that is resumed asks for them again.
            /// </summary>
            internal Dictionary<long, (bool Blocked, int Depth)> Failures { get; private set; } = new();

            /// <summary>Starts an evaluation that must finish before the one in progress continues.</summary>
            internal (List<PendingFormulaCell>, Dictionary<long, (bool, int)>) BeginIndependentEvaluation() {
                var previous = (Nested, Failures);
                Nested = new List<PendingFormulaCell>();
                Failures = new Dictionary<long, (bool Blocked, int Depth)>();
                return previous;
            }

            internal void EndIndependentEvaluation((List<PendingFormulaCell> Nested, Dictionary<long, (bool, int)> Failures) previous) {
                Nested = previous.Nested;
                Failures = previous.Failures;
            }
        }

        /// <summary>
        /// Evaluates a formula cell and every formula it depends on. A dependency chain of any length fits the caller's
        /// stack: past a fixed nesting the chain is unwound, its cells wait in a list, and the deepest one is calculated
        /// first. Waiting cells still count as being evaluated, so circular references are found as in a direct descent.
        /// </summary>
        private bool TryEvaluateFormulaCellValue(ExcelFormulaCell cell, out FormulaArgumentValue result,
            IReadOnlyDictionary<uint, SharedFormulaDefinition>? sharedFormulaDefinitions = null, ExcelSheet? dependencyCaller = null) {
            FormulaEvaluationGuardState? guard = _formulaEvaluationGuardState;
            if (guard == null || _formulaEvaluationStack == null || guard.Nested.Count > 0 || guard.Suspended != null)
                return TryEvaluateNestedFormulaCell(cell, out result, sharedFormulaDefinitions, dependencyCaller);

            // Spill planning can calculate a cell later that it could not calculate at first.
            if (_excelDocument.HasCellMetadataPart) guard.Failures.Clear();
            bool blocked = guard.DependencyGuardBlocked;
            bool evaluated = TryEvaluateNestedFormulaCell(cell, out result, sharedFormulaDefinitions, dependencyCaller);
            return guard.Suspended == null ? evaluated : ResumeFormulaChain(guard, blocked, out result);
        }

        private bool ResumeFormulaChain(FormulaEvaluationGuardState guard, bool blocked, out FormulaArgumentValue result) {
            HashSet<long> stack = _formulaEvaluationStack!;
            var waiting = new List<PendingFormulaCell>();
            try {
                while (true) {
                    if (guard.Suspended is { } suspended) {
                        guard.Suspended = null;
                        waiting.AddRange(suspended);
                        for (int index = 0; index < suspended.Count - 1; index++) stack.Add(suspended[index].Key);
                    }
                    int last = waiting.Count - 1;
                    PendingFormulaCell next = waiting[last];
                    waiting.RemoveAt(last);
                    stack.Remove(next.Key);
                    // Unwinding marked the chain as blocked. Only the cells that fail again are.
                    guard.DependencyGuardBlocked = blocked;
                    bool evaluated = next.Sheet.TryEvaluateNestedFormulaCell(next.Cell, out result, next.SharedDefinitions);
                    if (guard.Suspended == null && last == 0) return evaluated;
                }
            } finally {
                guard.Suspended = null;
                foreach (PendingFormulaCell cell in waiting) stack.Remove(cell.Key);
            }
        }

        /// <summary>
        /// Unwinds the chain so <paramref name="next"/> can be evaluated first. The outermost cell cannot give up more
        /// stack, and an iteration step must see its provisional values, so neither suspends.
        /// </summary>
        private bool TrySuspendFormulaChain(PendingFormulaCell? next) {
            FormulaEvaluationGuardState? guard = _formulaEvaluationGuardState;
            if (guard == null || guard.Suspended != null || guard.Nested.Count < (next.HasValue ? 1 : 2)
                || _formulaCalculationContext is { } context && (context.IterationPreview != null || context.CircularSweepInputs != null))
                return false;
            var suspended = new List<PendingFormulaCell>(guard.Nested);
            if (next.HasValue) suspended.Add(next.Value);
            guard.Suspended = suspended;
            return true;
        }

        private bool TryGetFailedFormulaCell(long key) {
            if (_formulaCalculationContext?.IterationPreview != null
                || !_formulaEvaluationGuardState!.Failures.TryGetValue(key, out (bool Blocked, int Depth) failure)
                || failure.Blocked && failure.Depth > _formulaEvaluationStack!.Count
                    && _excelDocument.Calculation.MaxDependencyDepth != int.MaxValue) return false;
            if (failure.Blocked) BlockCurrentFormulaByDependencyGuard();
            return true;
        }
    }
}
