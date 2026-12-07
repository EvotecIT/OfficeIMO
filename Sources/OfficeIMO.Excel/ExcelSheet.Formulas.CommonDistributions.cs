namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsCommonDistributionFunction(string function) => function is
            "BINOM.DIST" or "BINOMDIST" or "POISSON.DIST" or "POISSON"
            or "EXPON.DIST" or "EXPONDIST" or "LOGNORM.DIST" or "LOGNORMDIST" or "LOGNORM.INV" or "LOGINV"
            or "WEIBULL.DIST" or "WEIBULL"
            or "F.DIST" or "F.DIST.RT" or "F.INV" or "F.INV.RT" or "FDIST" or "FINV";

        private bool TryEvaluateCommonDistribution(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            int count = function is "BINOM.DIST" or "BINOMDIST" or "LOGNORM.DIST" or "WEIBULL.DIST" or "WEIBULL" or "F.DIST" ? 4 : 3;
            if (tokens.Count != count) return false;
            bool hasCumulative = function is not ("LOGNORMDIST" or "LOGNORM.INV" or "LOGINV" or "F.DIST.RT" or "F.INV" or "F.INV.RT" or "FDIST" or "FINV");
            int numericCount = hasCumulative ? count - 1 : count;
            var numbers = new double[3];
            for (int i = 0; i < numericCount; i++) {
                if (string.IsNullOrWhiteSpace(tokens[i])) continue;
                if (!TryFinancialScalar(tokens[i], out numbers[i], out result)) return false;
                if (result.IsError) return true;
            }
            bool cumulative = function == "LOGNORMDIST";
            if (hasCumulative && (!TryReadDistributionCumulative(tokens[count - 1], out cumulative, out result) || result.IsError)) return result.IsError;

            double value;
            try {
                value = EvaluateCommonDistribution(function, numbers, cumulative);
            } catch (ExcelFormulaDistributions.NonConvergenceException) {
                return false;
            }
            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private bool TryReadDistributionCumulative(string token, out bool cumulative, out FormulaArgumentValue error) {
            cumulative = false;
            error = default;
            if (string.IsNullOrWhiteSpace(token)) return true;
            if (!TryResolveFormulaArgument(token, out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
            if (value.IsError) error = value;
            else if (value.Number.HasValue) cumulative = value.Number.Value != 0;
            else if (value.HasValue && !bool.TryParse(value.Text, out cumulative)) error = FormulaArgumentValue.Error("#VALUE!");
            return true;
        }

        private static double EvaluateCommonDistribution(string function, double[] numbers, bool cumulative) {
            double first = numbers[0], second = numbers[1], third = numbers[2];
            if (function is "BINOM.DIST" or "BINOMDIST") {
                if (first < 0 || second < 0 || third < 0 || third > 1) return double.NaN;
                double successes = Math.Truncate(first), trials = Math.Truncate(second);
                if (successes > trials) return double.NaN;
                return cumulative
                    ? ExcelFormulaDistributions.BinomialCumulative(successes, trials, third)
                    : ExcelFormulaDistributions.BinomialMass(successes, trials, third);
            }

            if (function is "POISSON.DIST" or "POISSON") {
                if (first < 0) return double.NaN;
                double events = Math.Truncate(first);
                // Excel evaluates the single exponential term at zero before checking the mean's domain.
                if (events == 0) return Math.Exp(-second);
                if (second < 0) return double.NaN;
                return cumulative
                    ? ExcelFormulaDistributions.PoissonCumulative(events, second)
                    : ExcelFormulaDistributions.PoissonMass(events, second);
            }

            if (function is "EXPON.DIST" or "EXPONDIST") {
                if (first < 0 || second <= 0) return double.NaN;
                double product = -first * second;
                if (!IsFinite(product)) return double.NaN;
                return cumulative ? -FinancialExpm1(product) : second * Math.Exp(product);
            }

            if (function is "WEIBULL.DIST" or "WEIBULL") {
                if (first < 0 || second <= 0 || third <= 0) return double.NaN;
                if (first == 0) return 0;
                double normalized = first / third;
                double logNormalized = normalized > 0 && IsFinite(normalized) ? Math.Log(normalized) : Math.Log(first) - Math.Log(third);
                double power = Math.Exp(second * logNormalized);
                if (double.IsPositiveInfinity(power)) return double.NaN;
                if (cumulative) return -FinancialExpm1(-power);
                double density = (second / third) / Math.Exp((1 - second) * logNormalized) * Math.Exp(-power);
                return IsFinite(density) ? density : Math.Exp(Math.Log(second) - Math.Log(third) + (second - 1) * logNormalized - power);
            }

            if (function is "F.DIST" or "F.DIST.RT" or "F.INV" or "F.INV.RT" or "FDIST" or "FINV") {
                double numeratorDegrees = Math.Truncate(second);
                double denominatorDegrees = Math.Truncate(third);
                if (numeratorDegrees < 1 || numeratorDegrees > 1e10 || denominatorDegrees < 1 || denominatorDegrees > 1e10 || first < 0)
                    return double.NaN;
                if (function is "F.INV" or "F.INV.RT" or "FINV") {
                    bool upper = function != "F.INV";
                    if (first > 1) return double.NaN;
                    return ExcelFormulaDistributions.FInverse(first, numeratorDegrees, denominatorDegrees, upper);
                }
                return ExcelFormulaDistributions.FDistribution(first, numeratorDegrees, denominatorDegrees,
                    cumulative || function != "F.DIST", function != "F.DIST");
            }

            if (third <= 0) return double.NaN;
            if (function is "LOGNORM.INV" or "LOGINV") {
                if (first <= 0 || first >= 1) return double.NaN;
                return Math.Exp(second + third * ExcelFormulaDistributions.NormalInverse(first));
            }

            if (first <= 0) return double.NaN;
            double z = (Math.Log(first) - second) / third;
            return cumulative
                ? ExcelFormulaDistributions.NormalCumulative(z)
                : ExcelFormulaDistributions.NormalDensity(z) / third / first;
        }
    }
}
