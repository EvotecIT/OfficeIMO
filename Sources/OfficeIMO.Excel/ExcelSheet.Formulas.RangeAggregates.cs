namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsRangeAggregateFunction(string function) =>
            function is "SUM" or "AVERAGE" or "MIN" or "MAX" or "COUNT";

        /// <summary>Reads an unqualified A1 range, or a formula shape's range resolved against the evaluating cell.</summary>
        private bool TryParseUnqualifiedRangeArgument(string args, out int r1, out int c1, out int r2, out int c2) {
            if (!ExcelFormulaShape.IsShapeReference(args)) return ExcelA1.TryParseRange(args.Replace("$", string.Empty), out r1, out c1, out r2, out c2)
                || args.IndexOf(':') >= 0 && TryParseQualifiedFormulaWholeRange(args, this, out _, out r1, out c1, out r2, out c2, out _);
            FormulaReferenceSyntax syntax = GetFormulaReferenceSyntax(args);
            r1 = syntax.R1;
            c1 = syntax.C1;
            r2 = syntax.R2;
            c2 = syntax.C2;
            return syntax.IsRange;
        }

        /// <summary>
        /// Folds an aggregate over one plain range without materializing its cells. Any other argument shape
        /// returns <paramref name="handled"/> false and takes the general argument route, which sets the contract.
        /// </summary>
        private bool TryEvaluateRangeAggregate(string function, string args, out double result, out FormulaArgumentValue error, out bool handled) {
            result = 0;
            error = default;
            handled = false;
            if (args.IndexOf('!') >= 0
                || !TryParseUnqualifiedRangeArgument(args, out int r1, out int c1, out int r2, out int c2)) {
                return false;
            }
            int lastRow = GetStoredRangeBottom(this, r1, c1, r2, c2);
            if (lastRow != r2 && !HasDynamicFormulaArrays) c2 = Math.Min(c2, Math.Max(GetUsedFormulaExtent().Columns, c1));
            r2 = lastRow;
            if (((long)r2 - r1 + 1) * ((long)c2 - c1 + 1) > MaxVisitedFormulaRangeCells) return false;

            handled = true;
            // Running totals read ever longer parts of one column, so a column of plain values is read once for all of them.
            FormulaArgumentValue[]? plainColumn = null;
            if (c1 == c2 && r2 - r1 >= 256 && _formulaEvaluationCache != null && GetUsedFormulaExtent().Rows is int usedRows && usedRows >= r2)
                TryGetPlainCalculatedRange(this, 1, c1, usedRows, c1, out plainColumn);
            FormulaRangeFold fold = plainColumn != null
                ? FoldPlainColumn(plainColumn, r1, r2)
                : FoldCalculatedRange(r1, c1, r2, c2);

            if (fold.Unresolved) return false;
            if (_formulaReferenceError.IsError) { error = _formulaReferenceError; return false; }
            if (function == "COUNT") { result = fold.Count; return true; }
            if (fold.FirstError.IsError) { error = fold.FirstError; return false; }
            if (fold.Count == 0) {
                if (function == "AVERAGE") { error = FormulaArgumentValue.Error("#DIV/0!"); return false; }
                return true;
            }

            result = function switch {
                "SUM" => fold.Sum,
                "AVERAGE" => fold.Sum / fold.Count,
                "MIN" => fold.MinimumIsNaN ? double.NaN : fold.Minimum,
                _ => fold.Maximum
            };
            return true;
        }

        /// <summary>
        /// Folds part of a column of plain values. Ranges that start at the same row share the work up to their end,
        /// so running totals cost one read of the column. The additions keep their order, and with it their rounding.
        /// </summary>
        private FormulaRangeFold FoldPlainColumn(FormulaArgumentValue[] column, int r1, int r2) {
            FormulaCalculationContext context = _formulaCalculationContext!;
            FormulaRangeFold fold = new();
            // A column the pass has no room to keep is folded and forgotten.
            if (!context.IsKept(column)) {
                for (int row = r1; row <= r2; row++) fold.Add(column[row - 1]);
                return fold;
            }
            var key = (column, r1);
            if (!context.ColumnFolds.TryGetValue(key, out List<FormulaRangeFold>? steps)) {
                steps = new List<FormulaRangeFold>();
                context.ColumnFolds.Add(key, steps);
            }
            int known = Math.Min((r2 - r1 + 1) / FormulaRangeFold.StepRows, steps.Count);
            if (known != 0) fold = steps[known - 1];
            for (int row = r1 + known * FormulaRangeFold.StepRows; row <= r2; row++) {
                fold.Add(column[row - 1]);
                if ((row - r1 + 1) % FormulaRangeFold.StepRows == 0 && (row - r1 + 1) / FormulaRangeFold.StepRows == steps.Count + 1
                    && context.ReserveColumnFold()) steps.Add(fold);
            }
            return fold;
        }

        /// <summary>
        /// Folds a range cell by cell, or returns the fold an earlier formula of the pass made of the same cells and
        /// charges the dependency depth they recorded, as resolving each of them again would.
        /// </summary>
        private FormulaRangeFold FoldCalculatedRange(int r1, int c1, int r2, int c2) {
            FormulaCalculationContext? context = ((long)r2 - r1 + 1) * ((long)c2 - c1 + 1) >= 256
                && _formulaCalculationContext is { IsDisposed: false, CircularSweepInputs: null, IterationPreview: null } current
                && ReferenceEquals(_formulaEvaluationCache, current.Cache) && _formulaEvaluationStack != null
                && _formulaEvaluationDepthFrames is { Count: > 0 } ? current : null;
            FormulaEvaluationDepthFrame? frame = context == null ? null : _formulaEvaluationDepthFrames!.Peek();
            var key = (FormulaSheetKey, r1, c1, r2, c2);
            if (context != null && context.RangeFolds.TryGetValue(key, out (FormulaRangeFold Fold, int Depth) kept)
                && _formulaEvaluationStack!.Count + kept.Depth <= _excelDocument.Calculation.MaxDependencyDepth) {
                frame!.IncludeChild(kept.Depth);
                return kept.Fold;
            }

            int previousDepth = frame?.TakeChildDepth() ?? 0;
            var fold = new FormulaRangeFold();
            for (int row = r1; row <= r2; row++) {
                for (int column = c1; column <= c2; column++) {
                    // Every dependency resolves even after a failure: later cells can still raise the guard.
                    fold.Add(ResolveFormulaDependency(this, row, column));
                }
            }
            if (frame == null) return fold;
            // Only a range whose every cell has its final value for the pass is kept.
            if (!fold.Unresolved && !frame.DependencyGuardBlocked && !frame.UsedUnevaluatedFormulaCache
                && frame.DirectIteration == null && !_formulaReferenceError.IsError)
                context!.RangeFolds[key] = (fold, frame.MaximumChildDepth);
            frame.IncludeChild(previousDepth);
            return fold;
        }

        /// <summary>What the range aggregates need to know about the cells read so far.</summary>
        internal struct FormulaRangeFold {
            internal const int StepRows = 256;

            private bool _hasNumber;
            private double _minimum;
            private double _maximum;

            internal bool Unresolved { get; private set; }
            internal FormulaArgumentValue FirstError { get; private set; }
            internal int Count { get; private set; }
            internal double Sum { get; private set; }
            internal bool MinimumIsNaN { get; private set; }
            internal readonly double Minimum => _hasNumber ? _minimum : double.PositiveInfinity;
            internal readonly double Maximum => _hasNumber ? _maximum : double.NaN;

            internal void Add(in FormulaArgumentValue value) {
                if (value.IsUnresolvedFormula) Unresolved = true;
                if (value.IsError && !FirstError.IsError) FirstError = value;
                if (!value.IsNumericAggregateValue) return;
                double number = value.Number!.Value;
                Count++;
                Sum += number;
                if (double.IsNaN(number)) MinimumIsNaN = true;
                else {
                    if (!_hasNumber || number < _minimum) _minimum = number;
                    if (!_hasNumber || number > _maximum) _maximum = number;
                    _hasNumber = true;
                }
            }
        }
    }
}
