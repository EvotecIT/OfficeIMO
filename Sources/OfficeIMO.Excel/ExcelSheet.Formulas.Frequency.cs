namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateFrequency(string arguments, out FormulaArrayValue array) {
            array = null!;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            int budget = MaxResolvedFormulaRangeCells;
            if (tokens.Count != 2) return false;
            if (tokens.Any(string.IsNullOrWhiteSpace)) { array = ArrayError("#VALUE!"); return true; }
            if (!TryReadStatisticalInput(tokens[0], ref budget, out var data, out bool dataAreCollection)
                || !TryReadStatisticalInput(tokens[1], ref budget, out var binValues, out bool binsAreCollection)
                || ContainsUnresolvedFormula(data) || ContainsUnresolvedFormula(binValues)) return false;
            if (_formulaReferenceError.IsError) { array = ArrayError(_formulaReferenceError.ErrorCode!); return true; }
            foreach (FormulaArgumentValue value in data) {
                if (value.IsError) { array = ArrayError(value.ErrorCode!); return true; }
            }
            // Text counts as nothing, but a single logical value, as an IF without its last argument gives, is no data at all.
            if (!dataAreCollection && data[0].IsBoolean && data[0].SourceCellKind == null) {
                array = ArrayError("#VALUE!");
                return true;
            }
            if (!binsAreCollection && binValues[0].IsError) {
                array = ArrayError(binValues[0].ErrorCode!);
                return true;
            }

            var bins = binValues.Where(IsStatisticalNumber).Select(value => value.Number!.Value).ToList();
            // The desktop engine uses a single bin at zero when no numeric bin remains.
            if (bins.Count == 0) bins.Add(0);
            if (bins.Count >= MaxFormulaArrayCells) return false;

            // Count into value-ordered intervals, then return counts in the original bin order.
            int[] sortedBins = Enumerable.Range(0, bins.Count).OrderBy(index => bins[index]).ToArray();
            var counts = new int[bins.Count + 1];
            foreach (FormulaArgumentValue item in data) {
                if (!IsStatisticalNumber(item)) continue;
                double value = item.Number!.Value;
                int lo = 0, hi = sortedBins.Length;
                while (lo < hi) {
                    int mid = lo + (hi - lo) / 2;
                    if (bins[sortedBins[mid]] < value) lo = mid + 1;
                    else hi = mid;
                }
                counts[lo == sortedBins.Length ? bins.Count : sortedBins[lo]]++;
            }

            array = new FormulaArrayValue(counts.Length, 1, counts.Select(count => FormulaArgumentValue.FromNumber(count)).ToArray());
            return true;
        }

        private bool TryEvaluateModeMultiple(string arguments, out FormulaArrayValue array) {
            array = null!;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count == 0 || tokens.Count > 254 || tokens.Count == 1 && string.IsNullOrWhiteSpace(tokens[0])) return false;
            var numbers = new List<double>();
            int budget = MaxResolvedFormulaRangeCells;
            FormulaArgumentValue error = default;
            foreach (string token in tokens) {
                if (string.IsNullOrWhiteSpace(token)) {
                    if (!error.IsError) error = FormulaArgumentValue.Error("#VALUE!");
                    continue;
                }
                if (!TryReadStatisticalInput(token, ref budget, out var values, out _)
                    || ContainsUnresolvedFormula(values)) return false;
                if (values.Count == 1 && !values[0].HasValue && !error.IsError)
                    error = FormulaArgumentValue.Error("#VALUE!");
                foreach (FormulaArgumentValue value in values) {
                    if (value.IsError && !error.IsError) error = value;
                    if (IsStatisticalNumber(value)) numbers.Add(value.Number!.Value);
                }
            }
            if (_formulaReferenceError.IsError) error = _formulaReferenceError;
            if (error.IsError) { array = ArrayError(error.ErrorCode!); return true; }

            var counts = numbers.GroupBy(number => number).Select(group => (Number: group.Key, Count: group.Count())).ToArray();
            int largest = counts.Length == 0 ? 0 : counts.Max(group => group.Count);
            if (largest < 2) { array = ArrayError("#N/A"); return true; }
            var modes = counts.Where(group => group.Count == largest).Select(group => FormulaArgumentValue.FromNumber(group.Number)).ToArray();
            array = new FormulaArrayValue(modes.Length, 1, modes);
            return true;
        }

        private bool TryReadStatisticalInput(string token, ref int budget,
            out IReadOnlyList<FormulaArgumentValue> values, out bool isCollection) {
            if (TryResolveFormulaRange(token, out values, ref budget, out isCollection)) return true;
            if (isCollection || budget <= 0
                || !TryResolveFormulaArgument(token, out FormulaArgumentValue value)) return false;
            budget--;
            values = new[] { value };
            return true;
        }

        private static bool IsStatisticalNumber(FormulaArgumentValue value) =>
            value.IsNumericAggregateValue && !value.IsBoolean && IsFinite(value.Number!.Value);

        /// <summary>
        /// Lays a result over the range its array formula was entered in, as Excel does: one row or column repeats, cells past
        /// the result are #N/A and the rest of a larger result is left out. FREQUENCY and MODE.MULT never repeat their rows.
        /// </summary>
        private static FormulaArrayValue FitFixedArray(string formula, FormulaArrayValue source, int rows, int columns) {
            bool repeatRow = source.Rows == 1 && !(ExcelFormulaExpressionParser.TryParseFunctionCall(formula, out ExcelFormulaFunctionCallSyntax? call)
                && GetArrayFunctionName(call!.Name) is "FREQUENCY" or "MODE.MULT");
            var values = new FormulaArgumentValue[rows * columns];
            for (int row = 0; row < rows; row++) {
                for (int column = 0; column < columns; column++) {
                    values[row * columns + column] = (row < source.Rows || repeatRow) && (column < source.Columns || source.Columns == 1)
                        ? source.At(repeatRow ? 0 : row, source.Columns == 1 ? 0 : column) : FormulaArgumentValue.Error("#N/A");
                }
            }
            return new FormulaArrayValue(rows, columns, values);
        }
    }
}
