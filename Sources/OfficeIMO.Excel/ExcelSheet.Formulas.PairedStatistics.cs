using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluatePairedStatistics(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            bool standardError = function == "STEYX";
            int budget = MaxResolvedFormulaRangeCells;
            if (tokens.Count != 2) return false;
            if (tokens.Any(string.IsNullOrWhiteSpace)) { result = FormulaArgumentValue.Error("#VALUE!"); return true; }
            if (!TryReadPairedStatisticalInput(tokens[0], standardError, ref budget, out var y)
                || !TryReadPairedStatisticalInput(tokens[1], standardError, ref budget, out var x)) return false;
            if (_formulaReferenceError.IsError) { result = _formulaReferenceError; return true; }
            if (ContainsUnresolvedFormula(y) || ContainsUnresolvedFormula(x)) return false;

            foreach (FormulaArgumentValue value in y.Concat(x)) {
                if (value.IsError) { result = value; return true; }
            }
            if (y.Count != x.Count) { result = FormulaArgumentValue.Error("#N/A"); return true; }

            int count = 0;
            double sumX = 0, sumY = 0;
            for (int index = 0; index < x.Count; index++) {
                if (!IsStatisticalNumber(x[index]) || !IsStatisticalNumber(y[index])) continue;
                sumX += x[index].Number!.Value;
                sumY += y[index].Number!.Value;
                count++;
            }
            if (count < (standardError ? 3 : 2)) { result = FormulaArgumentValue.Error("#DIV/0!"); return true; }

            double meanX = sumX / count, meanY = sumY / count;
            double sumXX = 0, sumYY = 0, sumXY = 0;
            for (int index = 0; index < x.Count; index++) {
                if (!IsStatisticalNumber(x[index]) || !IsStatisticalNumber(y[index])) continue;
                double dx = x[index].Number!.Value - meanX;
                double dy = y[index].Number!.Value - meanY;
                sumXX += dx * dx;
                sumYY += dy * dy;
                sumXY += dx * dy;
            }
            if (sumXX == 0 || !standardError && sumYY == 0) { result = FormulaArgumentValue.Error("#DIV/0!"); return true; }
            double number = standardError
                ? Math.Sqrt(Math.Max(0, sumYY - sumXY * sumXY / sumXX) / (count - 2))
                : sumXY / (Math.Sqrt(sumXX) * Math.Sqrt(sumYY));
            result = IsFinite(number) ? FormulaArgumentValue.FromNumber(number) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private bool TryReadPairedStatisticalInput(string token, bool coerceScalar, ref int budget,
            out IReadOnlyList<FormulaArgumentValue> values) {
            if (!TryReadStatisticalInput(token, ref budget, out values, out bool isCollection)) return false;
            if (isCollection || !coerceScalar) return true;
            FormulaArgumentValue value = values[0];
            if (!value.IsError && !value.IsUnresolvedFormula) {
                if (value.Number is double number)
                    value = FormulaArgumentValue.FromNumber(number);
                else if (double.TryParse(value.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out number) && IsFinite(number))
                    value = FormulaArgumentValue.FromNumber(number);
                else if (value.HasValue)
                    value = FormulaArgumentValue.Error("#VALUE!");
            }
            values = new[] { value };
            return true;
        }
    }
}
