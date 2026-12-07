using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal readonly struct FormulaIterationOptions {
            internal FormulaIterationOptions(int maximumIterations, double maximumChange) {
                MaximumIterations = maximumIterations;
                MaximumChange = maximumChange;
            }

            internal int MaximumIterations { get; }
            internal double MaximumChange { get; }
        }

        internal sealed class DirectFormulaIteration {
            private readonly FormulaIterationOptions _options;
            private int _completedIterations;

            internal DirectFormulaIteration(FormulaIterationOptions options, FormulaArgumentValue seed,
                List<FormulaIterationDependent> dependents) {
                _options = options;
                PreviousValue = seed;
                Dependents = dependents;
            }

            internal FormulaArgumentValue PreviousValue { get; private set; }
            internal List<FormulaIterationDependent> Dependents { get; }
            internal bool AtIterationLimit => _completedIterations + 1 >= _options.MaximumIterations;

            internal bool Advance(FormulaArgumentValue result, double dependentChange) {
                if (++_completedIterations >= _options.MaximumIterations
                    || result.IsError || result.IsUnevaluatedFormulaCache
                    || !result.Number.HasValue || !PreviousValue.Number.HasValue) return false;
                double change = Math.Max(dependentChange, Math.Abs(result.Number.Value - PreviousValue.Number.Value));
                if (change == 0 || change < _options.MaximumChange) return false;
                PreviousValue = result;
                return true;
            }
        }

        internal sealed class FormulaIterationDependent {
            internal FormulaIterationDependent(long key, ExcelFormulaCell cell, FormulaArgumentValue seed) {
                Key = key;
                Cell = cell;
                PreviousValue = seed;
            }

            internal long Key { get; }
            internal ExcelFormulaCell Cell { get; }
            internal FormulaArgumentValue PreviousValue { get; set; }
        }

        private bool TryGetDirectIterationValue(ExcelFormulaCell cell, string reference, FormulaEvaluationDepthFrame frame,
            out FormulaArgumentValue result) {
            result = default;
            if (frame.DirectIteration == null) {
                if (cell.FormulaKind == ExcelFormulaKind.Array || _formulaCalculationContext == null
                    || _formulaCalculationContext.GetIterationOptions(_excelDocument) is not FormulaIterationOptions options
                    || !TryParseCellReference(reference, out int row, out int column)) return false;
                FormulaArgumentValue seed = ResolveFormulaArgumentSnapshot(row, column,
                    unresolvedFormula: false, withoutFormula: false, unevaluatedFormulaCache: false);
                if (!seed.HasValue) seed = FormulaArgumentValue.FromNumber(0);
                if (!seed.Number.HasValue || seed.IsBoolean
                    || !TryGetIterationDependents(reference, options, out List<FormulaIterationDependent> dependents)) return false;
                frame.DirectIteration = new DirectFormulaIteration(options, seed, dependents);
            }
            result = frame.DirectIteration.PreviousValue;
            return true;
        }

        private bool TryGetIterationDependents(string reference, FormulaIterationOptions options,
            out List<FormulaIterationDependent> dependents) {
            dependents = new List<FormulaIterationDependent>();
            ExcelFormulaDependencyGraph graph = _formulaCalculationContext!.GetIterationDependencyGraph(_excelDocument);
            ExcelFormulaDependencyNode? root = graph.FindNode(Name, reference);
            if (root == null || !root.IsCircular) return false;
            var nodes = graph.Nodes.ToDictionary(node => node.Reference, StringComparer.OrdinalIgnoreCase);
            var pending = new Queue<string>(root.Dependents);
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { root.Reference };
            while (pending.Count != 0) {
                string item = pending.Dequeue();
                if (!visited.Add(item)) continue;
                ExcelFormulaDependencyNode node = nodes[item];
                if (node.IsCircular || !string.Equals(Name, node.SheetName, StringComparison.OrdinalIgnoreCase)
                    || !TryParseCellReference(node.CellReference, out int row, out int column)
                    || (long)(dependents.Count + 2) * options.MaximumIterations > MaxResolvedFormulaRangeCells) return false;
                ExcelFormulaCell cell = GetFormulaCell(row, column);
                if (!cell.HasFormula || cell.FormulaKind == ExcelFormulaKind.Array) return false;
                FormulaArgumentValue seed = ResolveFormulaArgumentSnapshot(row, column,
                    unresolvedFormula: false, withoutFormula: false, unevaluatedFormulaCache: false);
                if (!seed.HasValue) seed = FormulaArgumentValue.FromNumber(0);
                dependents.Add(new FormulaIterationDependent(GetFormulaEvaluationCacheKey(node.CellReference), cell, seed));
                foreach (string dependent in node.Dependents) pending.Enqueue(dependent);
            }
            return true;
        }

        private bool TryMeasureIterationDependents(DirectFormulaIteration iteration, long iterativeKey, FormulaArgumentValue result,
            out double maximumChange) {
            maximumChange = 0;
            if (iteration.Dependents.Count == 0 || iteration.AtIterationLimit || result.IsError) return true;
            FormulaCalculationContext context = _formulaCalculationContext!;
            context.Ranges.Clear();
            context.Cache[iterativeKey] = result;
            context.DepthCache[iterativeKey] = 1;
            bool previousBlock = context.GuardState.DependencyGuardBlocked;
            FormulaEvaluationDepthFrame previewFrame = FormulaEvaluationDepthFrame.Rent();
            _formulaEvaluationDepthFrames!.Push(previewFrame);
            try {
                foreach (FormulaIterationDependent dependent in iteration.Dependents) {
                    // This cell can already be the caller of the iterative root. Its
                    // preview sees the provisional root value and will be recalculated later.
                    bool caller = context.Stack.Remove(dependent.Key);
                    try {
                        if (!TryEvaluateFormulaCellValue(dependent.Cell, out FormulaArgumentValue value)
                            || value.IsUnevaluatedFormulaCache) return false;
                        if (value.Number.HasValue && dependent.PreviousValue.Number.HasValue) {
                            maximumChange = Math.Max(maximumChange,
                                Math.Abs(value.Number.Value - dependent.PreviousValue.Number.Value));
                        } else if (value.IsError != dependent.PreviousValue.IsError
                            || value.Text != dependent.PreviousValue.Text) {
                            maximumChange = double.PositiveInfinity;
                        }
                        dependent.PreviousValue = value;
                    } finally {
                        if (caller) context.Stack.Add(dependent.Key);
                    }
                }
                return true;
            } finally {
                _formulaEvaluationDepthFrames.Pop();
                FormulaEvaluationDepthFrame.Return(previewFrame);
                context.GuardState.DependencyGuardBlocked = previousBlock;
                context.Cache.Remove(iterativeKey);
                context.DepthCache.Remove(iterativeKey);
                foreach (FormulaIterationDependent dependent in iteration.Dependents) {
                    context.Cache.Remove(dependent.Key);
                    context.DepthCache.Remove(dependent.Key);
                }
                context.Ranges.Clear();
            }
        }

        private static FormulaIterationOptions? ReadIterationOptions(ExcelDocument document) =>
            document.ReadWorkbookMarkup<FormulaIterationOptions?>(static workbook => {
                var properties = workbook.Child(OfficeXmlNamespaces.SpreadsheetML, "calcPr");
                if (properties.BooleanAttribute("iterate") != true) return null;
                uint count = properties.UInt32Attribute("iterateCount") ?? 100;
                double delta = properties.DoubleAttribute("iterateDelta") ?? 0.001;
                return count > 0 && count <= MaxResolvedFormulaRangeCells && delta >= 0 && IsFinite(delta)
                    ? new FormulaIterationOptions((int)count, delta) : null;
            });
    }
}
