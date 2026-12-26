using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Makes an error the value of the function being calculated.</summary>
        private bool FailFormula(string code) {
            if (!_formulaReferenceError.IsError) _formulaReferenceError = FormulaArgumentValue.Error(code);
            return true;
        }

        private bool TryEvaluateRankedAggregate(string function, string args, out double result) {
            result = 0;
            var tokens = SplitFormulaArguments(args);
            if (tokens.Count != 2 || !TryResolveFormulaValueArgument(tokens[1], out FormulaArgumentValue rankValue)
                || !rankValue.IsError && !rankValue.Number.HasValue
                || !TryResolveFormulaArguments(tokens[0], out var values)
                || values.Any(value => value.IsUnresolvedFormula)) return false;
            if (_formulaReferenceError.IsError) return true;
            if (values.Append(rankValue).FirstOrDefault(value => value.IsError) is { IsError: true } error) {
                _formulaReferenceError = error;
                return true;
            }
            var sorted = values.Where(value => value.IsNumericAggregateValue).Select(value => value.Number!.Value)
                .OrderBy(value => value).ToList();
            double rank = Math.Ceiling(rankValue.Number!.Value);
            if (rank < 1 || rank > sorted.Count) return FailFormula("#NUM!");
            result = function == "LARGE" ? sorted[sorted.Count - (int)rank] : sorted[(int)rank - 1];
            return true;
        }

        private static bool HasOmittedArgument(string args) =>
            args.IndexOf(',') >= 0 && SplitFormulaArguments(args).Contains(string.Empty);

        private bool TryEvaluateStatisticalFunction(string function, string args, out double result) {
            result = 0;
            bool acceptsSheetSpans = AcceptsThreeDimensionalFormulaArguments(function);
            if (string.IsNullOrWhiteSpace(args) || HasOmittedArgument(args) || !TryResolveFormulaArguments(args, out var arguments, out _, acceptsSheetSpans)
                || arguments.Any(value => value.IsUnresolvedFormula)) {
                return false;
            }
            if (_formulaReferenceError.IsError) return true;
            // MODE reads no text written as an argument, not even one that spells a number.
            if (function is "MODE" or "MODE.SNGL" && SplitFormulaArguments(args).Any(token => ExcelFormulaExpressionParser.TryParseTextLiteral(token, out _)))
                return FailFormula("#VALUE!");
            foreach (FormulaArgumentValue value in arguments) {
                if (value.IsError) {
                    _formulaReferenceError = value;
                    return true;
                }
                // Text and blanks in references are skipped, while text written as an argument is no number.
                if (value.SourceCellKind == null && value.HasValue && !value.Number.HasValue) return FailFormula("#VALUE!");
            }

            var numbers = arguments.Where(value => value.IsNumericAggregateValue).Select(value => value.Number!.Value).ToList();
            if (function == "AVEDEV" || function == "DEVSQ") {
                if (numbers.Count == 0) return FailFormula("#NUM!");

                double average = numbers.Average();
                if (function == "AVEDEV") {
                    result = numbers.Sum(value => Math.Abs(value - average)) / numbers.Count;
                } else {
                    result = numbers.Sum(value => {
                        double delta = value - average;
                        return delta * delta;
                    });
                }

                return IsFinite(result);
            }

            if (function == "MODE.SNGL" || function == "MODE") {
                return TryCalculateModeSingle(numbers, out result) || FailFormula("#N/A");
            }

            if (function == "GEOMEAN") {
                if (numbers.Count == 0 || numbers.Any(value => value <= 0d)) return FailFormula("#NUM!");

                double averageLog = numbers.Sum(Math.Log) / numbers.Count;
                result = Math.Exp(averageLog);
                return IsFinite(result);
            }

            if (function == "HARMEAN") {
                if (numbers.Count == 0 || numbers.Any(value => value <= 0d)) return FailFormula("#NUM!");

                double reciprocalSum = numbers.Sum(value => 1d / value);
                if (Math.Abs(reciprocalSum) < double.Epsilon) {
                    return false;
                }

                result = numbers.Count / reciprocalSum;
                return IsFinite(result);
            }

            if (function == "VAR.S" || function == "STDEV.S") {
                if (numbers.Count < 2) return FailFormula("#DIV/0!");

                double variance = CalculateVariance(numbers, sample: true);
                result = function == "STDEV.S" ? Math.Sqrt(variance) : variance;
                return IsFinite(result);
            }

            if (function == "VAR.P" || function == "STDEV.P") {
                if (numbers.Count < 1) return FailFormula("#DIV/0!");

                double variance = CalculateVariance(numbers, sample: false);
                result = function == "STDEV.P" ? Math.Sqrt(variance) : variance;
                return IsFinite(result);
            }

            return false;
        }

        private static bool TryCalculateModeSingle(IReadOnlyList<double> numbers, out double result) {
            result = 0;
            if (numbers.Count == 0) {
                return false;
            }

            var groups = numbers
                .Select((value, index) => new { Value = value, Index = index })
                .GroupBy(item => item.Value)
                .Select(group => new { Value = group.Key, Count = group.Count(), FirstIndex = group.Min(item => item.Index) })
                .OrderByDescending(group => group.Count)
                .ThenBy(group => group.FirstIndex)
                .ToList();

            if (groups.Count == 0 || groups[0].Count < 2) {
                return false;
            }

            result = groups[0].Value;
            return IsFinite(result);
        }

        private static double CalculateVariance(IReadOnlyList<double> numbers, bool sample) {
            double average = numbers.Average();
            double sumSquares = numbers.Sum(value => {
                double delta = value - average;
                return delta * delta;
            });
            return sumSquares / (sample ? numbers.Count - 1 : numbers.Count);
        }

        private static bool TryCalculateLinearRegression(
            IReadOnlyList<double> knownX,
            IReadOnlyList<double> knownY,
            out double slope,
            out double intercept,
            out double correlation,
            bool requireCorrelation = true) {
            slope = 0;
            intercept = 0;
            correlation = 0;
            if (knownX.Count != knownY.Count || knownX.Count < 2) {
                return false;
            }

            double averageX = knownX.Average();
            double averageY = knownY.Average();
            double sumXy = 0;
            double sumXx = 0;
            double sumYy = 0;
            for (int index = 0; index < knownX.Count; index++) {
                double xDelta = knownX[index] - averageX;
                double yDelta = knownY[index] - averageY;
                sumXy += xDelta * yDelta;
                sumXx += xDelta * xDelta;
                if (requireCorrelation) sumYy += yDelta * yDelta;
            }

            if (sumXx == 0 || (requireCorrelation && sumYy == 0)) {
                return false;
            }

            slope = sumXy / sumXx;
            intercept = averageY - slope * averageX;
            if (requireCorrelation) correlation = sumXy / Math.Sqrt(sumXx * sumYy);
            return IsFinite(slope) && IsFinite(intercept) && IsFinite(correlation);
        }

        private static bool AreFormulaNumbersEqual(double left, double right) {
            return left == right;
        }

        /// <summary>Places a number among sorted values from 0 to 1, or strictly between them for the exclusive form.</summary>
        private static bool TryEvaluatePercentRank(IReadOnlyList<double> numbers, double number, bool exclusive, out double result) {
            result = 0;
            var sorted = numbers.OrderBy(value => value).ToList();
            if (number < sorted[0] || number > sorted[sorted.Count - 1]) return false;
            int index = sorted.FindIndex(value => value >= number);
            double position = sorted[index] == number ? index : index - 1 + (number - sorted[index - 1]) / (sorted[index] - sorted[index - 1]);
            result = exclusive ? (position + 1d) / (sorted.Count + 1d) : position / (sorted.Count - 1d);
            return IsFinite(result);
        }

        private static bool TryCalculatePercentileExclusive(IReadOnlyList<double> numbers, double percentile, out double result) {
            result = 0;
            var sorted = numbers.OrderBy(value => value).ToList();
            double rank = percentile * (sorted.Count + 1d);
            if (rank < 1d || rank > sorted.Count) {
                return false;
            }

            int lowerRank = (int)Math.Floor(rank);
            int upperRank = (int)Math.Ceiling(rank);
            if (lowerRank == upperRank) {
                result = sorted[lowerRank - 1];
                return IsFinite(result);
            }

            double fraction = rank - lowerRank;
            double lower = sorted[lowerRank - 1];
            double upper = sorted[upperRank - 1];
            result = lower + (upper - lower) * fraction;
            return IsFinite(result);
        }

        private static double CalculatePercentileInclusive(IReadOnlyList<double> numbers, double percentile) {
            var sorted = numbers.OrderBy(value => value).ToList();
            if (sorted.Count == 1) {
                return sorted[0];
            }

            double rank = (sorted.Count - 1) * percentile;
            int lower = (int)Math.Floor(rank);
            int upper = (int)Math.Ceiling(rank);
            if (lower == upper) {
                return sorted[lower];
            }

            double fraction = rank - lower;
            return sorted[lower] + (sorted[upper] - sorted[lower]) * fraction;
        }

    }
}
