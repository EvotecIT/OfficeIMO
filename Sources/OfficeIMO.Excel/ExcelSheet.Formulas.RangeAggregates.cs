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
            bool unresolved = false;
            FormulaArgumentValue firstError = default;
            int count = 0;
            double sum = 0, minimum = double.PositiveInfinity, maximum = double.NaN;
            bool minimumIsNaN = false;
            for (int row = r1; row <= r2; row++) {
                for (int column = c1; column <= c2; column++) {
                    // Every dependency resolves even after a failure: later cells can still raise the guard.
                    FormulaArgumentValue value = plainColumn != null ? plainColumn[row - 1] : ResolveFormulaDependency(this, row, column);
                    if (value.IsUnresolvedFormula) unresolved = true;
                    if (value.IsError && !firstError.IsError) firstError = value;
                    if (!value.IsNumericAggregateValue) continue;
                    double number = value.Number!.Value;
                    count++;
                    sum += number;
                    if (double.IsNaN(number)) minimumIsNaN = true;
                    else {
                        if (number < minimum) minimum = number;
                        if (double.IsNaN(maximum) || number > maximum) maximum = number;
                    }
                }
            }

            if (unresolved) return false;
            if (_formulaReferenceError.IsError) { error = _formulaReferenceError; return false; }
            if (function == "COUNT") { result = count; return true; }
            if (firstError.IsError) { error = firstError; return false; }
            if (count == 0) {
                if (function == "AVERAGE") { error = FormulaArgumentValue.Error("#DIV/0!"); return false; }
                return true;
            }

            result = function switch {
                "SUM" => sum,
                "AVERAGE" => sum / count,
                "MIN" => minimumIsNaN ? double.NaN : minimum,
                _ => maximum
            };
            return true;
        }
    }
}
