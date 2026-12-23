using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsPairedStatistic(string function) => function is "PEARSON" or "STEYX" or "CORREL" or "RSQ" or "SLOPE" or "INTERCEPT"
            or "COVAR" or "COVARIANCE.P" or "COVARIANCE.S" or "SUMXMY2" or "SUMX2MY2" or "SUMX2PY2";

        /// <summary>Calculates a statistic of two equally long lists, leaving out every pair without two numbers.</summary>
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

            foreach (FormulaArgumentValue value in GetStoredValues(y).Concat(GetStoredValues(x))) {
                if (value.IsError) { result = value; return true; }
            }
            if (y.Count != x.Count) { result = FormulaArgumentValue.Error("#N/A"); return true; }

            // Past the last stored row of either range there is only a blank to pair with.
            int length = Math.Min(GetAggregateValues(x).Count, GetAggregateValues(y).Count);
            int count = 0;
            double sumX = 0, sumY = 0, squaresX = 0, squaresY = 0, differences = 0, squareDifferences = 0;
            for (int index = 0; index < length; index++) {
                if (!IsStatisticalNumber(x[index]) || !IsStatisticalNumber(y[index])) continue;
                double pairX = x[index].Number!.Value, pairY = y[index].Number!.Value;
                sumX += pairX;
                sumY += pairY;
                squaresX += pairX * pairX;
                squaresY += pairY * pairY;
                differences += (pairY - pairX) * (pairY - pairX);
                squareDifferences += pairY * pairY - pairX * pairX;
                count++;
            }
            // Excel's result for sums without a single pair is not documented, so its stored value is kept.
            if (count == 0 && function.StartsWith("SUMX", StringComparison.Ordinal)) return false;
            bool covariance = function[0] == 'C' && function != "CORREL";
            int minimum = standardError ? 3 : covariance && function != "COVARIANCE.S" || function.StartsWith("SUMX", StringComparison.Ordinal) ? 1 : 2;
            if (count < minimum) { result = FormulaArgumentValue.Error("#DIV/0!"); return true; }

            double meanX = sumX / count, meanY = sumY / count;
            double sumXX = 0, sumYY = 0, sumXY = 0;
            for (int index = 0; index < length; index++) {
                if (!IsStatisticalNumber(x[index]) || !IsStatisticalNumber(y[index])) continue;
                double dx = x[index].Number!.Value - meanX;
                double dy = y[index].Number!.Value - meanY;
                sumXX += dx * dx;
                sumYY += dy * dy;
                sumXY += dx * dy;
            }
            if (minimum > 1 && !covariance && sumXX == 0 || function is "PEARSON" or "CORREL" or "RSQ" && sumYY == 0) {
                result = FormulaArgumentValue.Error("#DIV/0!");
                return true;
            }
            double correlation = sumXY / (Math.Sqrt(sumXX) * Math.Sqrt(sumYY));
            double number = function switch {
                "STEYX" => Math.Sqrt(Math.Max(0, sumYY - sumXY * sumXY / sumXX) / (count - 2)),
                "SLOPE" => sumXY / sumXX,
                "INTERCEPT" => meanY - sumXY / sumXX * meanX,
                "RSQ" => sumXY / sumXX * (sumXY / sumYY),
                "COVARIANCE.S" => sumXY / (count - 1),
                "COVAR" or "COVARIANCE.P" => sumXY / count,
                "SUMXMY2" => differences,
                "SUMX2MY2" => squareDifferences,
                "SUMX2PY2" => squaresY + squaresX,
                _ => correlation
            };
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
