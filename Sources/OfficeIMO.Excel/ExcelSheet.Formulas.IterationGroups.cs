namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryRecoverCircularFormulaCell(ExcelFormulaCell cell, out FormulaArgumentValue result) {
            result = default;
            if (_formulaCalculationContext is not { CircularGroupCandidate: true, CircularGroupsAttempted: false } context
                || context.Stack.Count != 0 || !context.GuardState.DependencyGuardBlocked) return false;
            context.CircularGroupsAttempted = true;
            if (context.GetIterationOptions(_excelDocument) is not FormulaIterationOptions options) return false;

            ExcelFormulaDependencyGraph graph = context.GetIterationDependencyGraph(_excelDocument);
            if (graph.AnalysisTruncated) return false;
            var nodes = graph.Nodes.ToDictionary(node => node.Reference, StringComparer.OrdinalIgnoreCase);
            var pending = new Queue<string>(graph.CircularReferences
                .Where(group => group.References.Count > 1).SelectMany(group => group.References));
            var affected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            while (pending.Count != 0) {
                string reference = pending.Dequeue();
                if (!affected.Add(reference)) continue;
                foreach (string dependent in nodes[reference].Dependents) pending.Enqueue(dependent);
            }

            // Overlapping downstream calculations must run in the same sweep.
            // Independent groups can still recalculate when another group is unsupported.
            context.CircularGroupCells = new HashSet<long>();
            int remainingWork = MaxResolvedFormulaRangeCells;
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool evaluatedAny = false;
            foreach (string root in affected) {
                if (!visited.Add(root)) continue;
                pending.Enqueue(root);
                var group = new List<ExcelFormulaDependencyNode>();
                while (pending.Count != 0) {
                    var node = nodes[pending.Dequeue()];
                    group.Add(node);
                    foreach (string neighbor in node.FormulaDependencies.Concat(node.Dependents))
                        if (affected.Contains(neighbor) && visited.Add(neighbor)) pending.Enqueue(neighbor);
                }

                if (!TryReadCircularIterationSteps(context, group, out List<CircularFormulaStep> steps)
                    || (long)steps.Count * options.MaximumIterations > remainingWork) continue;

                remainingWork -= steps.Count * options.MaximumIterations;
                HashSet<long> inputs = PrepareCircularIterationInputs(context, group, nodes, steps);
                evaluatedAny |= TryCalculateCircularIterationSteps(context, options, steps, inputs);
            }

            context.GuardState.DependencyGuardBlocked = true;
            if (!evaluatedAny) return false;
            context.GuardState.DependencyGuardBlocked = false;
            if (TryEvaluateFormulaCellValue(cell, out result)) return true;
            context.GuardState.DependencyGuardBlocked = true;
            return false;
        }

        private bool PreserveUnsolvedCircularGroupCache(ExcelFormulaCell cell, FormulaCalculationContext context) =>
            context.CircularGroupCells is { } cells && NormalizeFormulaCellReference(cell.Reference) is string reference
            && cells.Contains(GetFormulaEvaluationCacheKey(reference));

        private bool TryReadCircularIterationSteps(FormulaCalculationContext context,
            List<ExcelFormulaDependencyNode> nodes, out List<CircularFormulaStep> steps) {
            steps = new List<CircularFormulaStep>(nodes.Count);
            bool supported = true;
            foreach (var node in nodes) {
                if (!TryGetFormulaReferenceSheet(node.SheetName, out ExcelSheet sheet)
                    || !TryParseCellReference(node.CellReference, out int row, out int column)) {
                    supported = false;
                    continue;
                }
                context.CircularGroupCells!.Add(sheet.GetFormulaEvaluationCacheKey(node.CellReference));
                ExcelFormulaCell cell = sheet.GetFormulaCell(row, column);
                if (!context.IsWorkbookPass && !string.Equals(Name, node.SheetName, StringComparison.OrdinalIgnoreCase)
                    || !cell.HasFormula || cell.FormulaKind != ExcelFormulaKind.Normal || string.IsNullOrEmpty(cell.FormulaText)
                    || sheet.FormulaTargetsTableHeader(cell)) {
                    supported = false;
                    continue;
                }
                FormulaArgumentValue seed = sheet.ResolveFormulaArgumentSnapshot(row, column,
                    unresolvedFormula: false, withoutFormula: false, unevaluatedFormulaCache: false);
                if (!seed.HasValue) seed = FormulaArgumentValue.FromNumber(0);
                if (seed.Number is not double number || seed.IsBoolean || !IsFinite(number)) {
                    supported = false;
                    continue;
                }
                steps.Add(new CircularFormulaStep(sheet, row, column, node.CellReference, cell.FormulaText!, seed));
            }
            if (!supported) return false;
            // Excel visits the circular cells and their dependents sheet-by-sheet in worksheet cell order.
            steps = steps.OrderBy(step => step.Sheet.Name, StringComparer.OrdinalIgnoreCase)
                .ThenBy(step => step.Row).ThenBy(step => step.Column).ToList();
            return steps.Count > 0;
        }

        private HashSet<long> PrepareCircularIterationInputs(FormulaCalculationContext context,
            List<ExcelFormulaDependencyNode> group, Dictionary<string, ExcelFormulaDependencyNode> nodes,
            List<CircularFormulaStep> steps) {
            var inputs = new HashSet<long>(steps.Select(step => step.Key));
            var members = new HashSet<string>(group.Select(node => node.Reference), StringComparer.OrdinalIgnoreCase);
            var external = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var node in group) {
                foreach (string reference in node.FormulaDependencies) {
                    if (members.Contains(reference) || !external.Add(reference)) continue;
                    var dependency = nodes[reference];
                    if (dependency.IsCircular || !TryGetFormulaReferenceSheet(dependency.SheetName, out ExcelSheet sheet)
                        || !TryParseCellReference(dependency.CellReference, out int row, out int column)) continue;
                    context.GuardState.DependencyGuardBlocked = false;
                    if (sheet.TryEvaluateFormulaCellValue(sheet.GetFormulaCell(row, column), out FormulaArgumentValue value)
                        && !value.IsUnevaluatedFormulaCache && !value.IsUnresolvedFormula)
                        inputs.Add(sheet.GetFormulaEvaluationCacheKey(dependency.CellReference));
                }
            }
            return inputs;
        }

        private static bool TryCalculateCircularIterationSteps(FormulaCalculationContext context,
            FormulaIterationOptions options, List<CircularFormulaStep> steps, HashSet<long> inputs) {
            bool originalGuard = context.GuardState.DependencyGuardBlocked;
            bool completed = false;
            foreach (CircularFormulaStep step in steps) {
                if (context.Cache.TryGetValue(step.Key, out FormulaArgumentValue previous)) step.Original = previous;
                if (context.DepthCache.TryGetValue(step.Key, out int depth)) step.OriginalDepth = depth;
                context.Cache[step.Key] = step.Seed;
                context.DepthCache[step.Key] = 1;
            }
            try {
                // All eligible formula inputs are already cached. Do not memoize an
                // undiscovered runtime dependency against provisional circular values.
                context.CircularSweepInputs = inputs;
                for (int iteration = 0; iteration < options.MaximumIterations; iteration++) {
                    double maximumChange = 0;
                    foreach (CircularFormulaStep step in steps) {
                        context.GuardState.DependencyGuardBlocked = false;
                        context.Ranges.Clear();
                        if (!step.Sheet.TryEvaluateCircularIterationStep(step, context, out FormulaArgumentValue value)) return false;
                        double before = context.Cache[step.Key].Number!.Value;
                        double after = value.Number!.Value;
                        maximumChange = Math.Max(maximumChange, Math.Abs(after - before));
                        context.Cache[step.Key] = value;
                    }
                    if (maximumChange == 0 || maximumChange < options.MaximumChange) break;
                }
                completed = true;
                return true;
            } finally {
                context.CircularSweepInputs = null;
                context.GuardState.DependencyGuardBlocked = originalGuard;
                context.Ranges.Clear();
                if (!completed) {
                    foreach (CircularFormulaStep step in steps) {
                        if (step.Original is FormulaArgumentValue value) context.Cache[step.Key] = value;
                        else context.Cache.Remove(step.Key);
                        if (step.OriginalDepth is int depth) context.DepthCache[step.Key] = depth;
                        else context.DepthCache.Remove(step.Key);
                    }
                }
            }
        }

        private bool TryEvaluateCircularIterationStep(CircularFormulaStep step, FormulaCalculationContext context,
            out FormulaArgumentValue value) {
            string? oldReference = _formulaEvaluationCellReference;
            int oldRow = _formulaShapeRow, oldColumn = _formulaShapeColumn;
            int oldScalarDepth = _scalarFormulaEvaluationDepth;
            var frame = FormulaEvaluationDepthFrame.Rent();
            context.DepthFrames.Push(frame);
            _formulaEvaluationCellReference = step.Reference;
            _formulaShapeRow = _formulaShapeColumn = _scalarFormulaEvaluationDepth = 0;
            try {
                return TryEvaluateFormulaValue(step.Formula, out value)
                    && value.Number is double number && IsFinite(number) && !value.IsBoolean && !value.IsError
                    && !frame.UsedUnevaluatedFormulaCache && !frame.DependencyGuardBlocked;
            } finally {
                _formulaEvaluationCellReference = oldReference;
                _formulaShapeRow = oldRow;
                _formulaShapeColumn = oldColumn;
                _scalarFormulaEvaluationDepth = oldScalarDepth;
                context.DepthFrames.Pop();
                FormulaEvaluationDepthFrame.Return(frame);
            }
        }

        private sealed class CircularFormulaStep {
            internal CircularFormulaStep(ExcelSheet sheet, int row, int column, string reference, string formula,
                FormulaArgumentValue seed) {
                Sheet = sheet;
                Row = row;
                Column = column;
                Reference = reference;
                Formula = formula;
                Seed = seed;
                Key = sheet.GetFormulaEvaluationCacheKey(reference);
            }

            internal ExcelSheet Sheet { get; }
            internal int Row { get; }
            internal int Column { get; }
            internal string Reference { get; }
            internal string Formula { get; }
            internal FormulaArgumentValue Seed { get; }
            internal long Key { get; }
            internal FormulaArgumentValue? Original { get; set; }
            internal int? OriginalDepth { get; set; }
        }
    }
}
