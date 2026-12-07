namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsBetaGammaDistribution(string function) => function is
            "BETA.DIST" or "BETA.INV" or "BETADIST" or "BETAINV" or "GAMMA.DIST" or "GAMMA.INV" or "GAMMADIST" or "GAMMAINV";

        private bool TryEvaluateBetaGammaDistribution(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            bool beta = function[0] == 'B';
            bool hasCumulative = function is "BETA.DIST" or "GAMMA.DIST" or "GAMMADIST";
            int required = hasCumulative ? 4 : 3;
            if (tokens.Count < required || tokens.Count > (beta ? required + 2 : required)) return false;

            var numbers = new double[3];
            for (int i = 0; i < numbers.Length; i++) {
                if (string.IsNullOrWhiteSpace(tokens[i])) continue;
                if (!TryFinancialScalar(tokens[i], out numbers[i], out result) || result.IsError) return result.IsError;
            }
            bool cumulative = function == "BETADIST";
            if (hasCumulative && (!TryReadDistributionCumulative(tokens[3], out cumulative, out result) || result.IsError)) return result.IsError;
            double lower = 0, upper = 1;
            if (beta && tokens.Count > required && !string.IsNullOrWhiteSpace(tokens[required])
                && (!TryFinancialScalar(tokens[required], out lower, out result) || result.IsError)) return result.IsError;
            if (beta && tokens.Count > required + 1 && !string.IsNullOrWhiteSpace(tokens[required + 1])
                && (!TryFinancialScalar(tokens[required + 1], out upper, out result) || result.IsError)) return result.IsError;

            bool inverse = function is "BETA.INV" or "BETAINV" or "GAMMA.INV" or "GAMMAINV";
            double value;
            try {
                value = beta ? EvaluateBetaDistribution(numbers[0], numbers[1], numbers[2], lower, upper, inverse, cumulative)
                    : EvaluateGammaDistribution(numbers[0], numbers[1], numbers[2], inverse, cumulative);
            } catch (ExcelFormulaDistributions.NonConvergenceException) {
                result = FormulaArgumentValue.Error("#N/A");
                return true;
            }
            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private static double EvaluateBetaDistribution(double x, double alpha, double beta, double lower, double upper,
            bool inverse, bool cumulative) {
            double width = upper - lower;
            if (alpha <= 0 || beta <= 0 || width <= 0 || !IsFinite(width)) return double.NaN;
            if (inverse) {
                if (x <= 0 || x >= 1) return double.NaN;
                double quantile = ExcelFormulaDistributions.BetaInverse(x, alpha, beta);
                return quantile > 0 ? lower + width * quantile : double.NaN;
            }
            if (x < lower || x > upper) return double.NaN;
            if (!cumulative) {
                // Excel tests the original argument before scaling to the unit interval.
                if (x == 0 && alpha <= 1 || x == 1 && beta <= 1) return double.NaN;
                if (x == lower || x == upper) return 0;
            }
            double standardized = (x - lower) / width;
            return cumulative
                ? ExcelFormulaDistributions.BetaCumulative(standardized, alpha, beta)
                : ExcelFormulaDistributions.BetaDensity(standardized, alpha, beta, width);
        }

        private static double EvaluateGammaDistribution(double x, double alpha, double scale, bool inverse, bool cumulative) {
            if (x < 0 || alpha <= 0 || scale <= 0) return double.NaN;
            if (inverse) {
                if (x > 1) return double.NaN;
                return ExcelFormulaDistributions.GammaInverse(x, alpha) * scale;
            }
            return cumulative
                ? ExcelFormulaDistributions.RegularizedGammaLower(alpha, x / scale)
                : ExcelFormulaDistributions.GammaDensity(x, alpha, scale);
        }
    }
}
