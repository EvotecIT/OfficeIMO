using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsDistributionFunction(string function) => function[0] switch {
            'N' => function is "NORM.DIST" or "NORM.INV" or "NORM.S.DIST" or "NORM.S.INV"
                or "NORMDIST" or "NORMINV" or "NORMSDIST" or "NORMSINV",
            'T' => function is "T.DIST" or "T.DIST.2T" or "T.DIST.RT" or "T.INV" or "T.INV.2T" or "TDIST" or "TINV",
            'C' => function is "CHISQ.DIST" or "CHISQ.DIST.RT" or "CHISQ.INV" or "CHISQ.INV.RT" or "CHIDIST" or "CHIINV",
            'F' => function is "FISHER" or "FISHERINV",
            'P' => function == "PHI",
            'G' => function == "GAUSS",
            'S' => function == "STANDARDIZE",
            _ => false
        };

        private static int DistributionArgumentCount(string function) => function switch {
            "NORM.DIST" or "NORMDIST" => 4,
            "NORM.INV" or "NORMINV" or "T.DIST" or "CHISQ.DIST" or "TDIST" or "STANDARDIZE" => 3,
            "NORM.S.INV" or "NORMSDIST" or "NORMSINV" or "FISHER" or "FISHERINV" or "PHI" or "GAUSS" => 1,
            _ => 2
        };

        // The scalar transforms have their own qualified numeric-text coercion.
        private bool TryEvaluateDistributionValue(string function, string args, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(args, preserveEmpty: true);
            int count = DistributionArgumentCount(function);
            if (tokens.Count != count) return false;
            bool scalarTransform = function is "FISHER" or "FISHERINV" or "PHI" or "GAUSS" or "STANDARDIZE";
            var numbers = new double[count];
            FormulaArgumentValue firstError = default;
            for (int index = 0; index < count; index++) {
                if (!scalarTransform && string.IsNullOrWhiteSpace(tokens[index])) return false;
                if (!TryResolveFormulaValueArgument(tokens[index], out FormulaArgumentValue value)) return false;
                if (value.IsUnresolvedFormula || scalarTransform && value.IsUnevaluatedFormulaCache) return false;
                if (!value.IsError && !value.Number.HasValue && (scalarTransform || value.HasValue)) {
                    if (index == count - 1 && function is "NORM.DIST" or "NORMDIST" or "NORM.S.DIST" or "T.DIST" or "CHISQ.DIST")
                        value = bool.TryParse(value.Text, out bool cumulative) ? FormulaArgumentValue.FromNumber(cumulative ? 1 : 0)
                            : FormulaArgumentValue.Error("#VALUE!");
                    else if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(
                        value.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out double converted))
                        value = FormulaArgumentValue.FromNumber(converted);
                    else if (!scalarTransform && MayBeNumberText(value.Text)) return false;
                    else
                        value = FormulaArgumentValue.Error("#VALUE!");
                }
                if (value.IsError) {
                    if (!firstError.IsError) firstError = value;
                    continue;
                }
                if (!IsFiniteFormulaNumber(value)) {
                    if (!scalarTransform) return false;
                    if (!firstError.IsError) firstError = FormulaArgumentValue.Error("#NUM!");
                    continue;
                }
                numbers[index] = value.Number!.Value;
            }
            if (firstError.IsError) {
                result = firstError;
                return true;
            }

            double outcome;
            try {
                outcome = EvaluateDistribution(function, numbers);
            } catch (ExcelFormulaDistributions.NonConvergenceException) {
                return false;
            }
            result = double.IsNaN(outcome) || double.IsInfinity(outcome)
                ? FormulaArgumentValue.Error("#NUM!")
                : new FormulaArgumentValue(outcome, InvariantNumberText.Get(outcome));
            return true;
        }

        /// <summary>Returns NaN for every argument Excel rejects with #NUM!.</summary>
        private static double EvaluateDistribution(string function, double[] n) {
            switch (function) {
                case "NORM.DIST":
                case "NORMDIST": {
                    if (n[2] <= 0) return double.NaN;
                    double z = (n[0] - n[1]) / n[2];
                    // Huge values of opposite sign overflow the difference although z itself is finite.
                    if (double.IsInfinity(z)) z = n[0] / n[2] - n[1] / n[2];
                    return n[3] != 0 ? ExcelFormulaDistributions.NormalCumulative(z) : ExcelFormulaDistributions.NormalDensity(z) / n[2];
                }
                case "NORM.INV":
                case "NORMINV":
                    if (n[0] <= 0 || n[0] >= 1 || n[2] <= 0) return double.NaN;
                    return n[1] + n[2] * ExcelFormulaDistributions.NormalInverse(n[0]);
                case "NORM.S.DIST":
                    return n[1] != 0 ? ExcelFormulaDistributions.NormalCumulative(n[0]) : ExcelFormulaDistributions.NormalDensity(n[0]);
                case "NORMSDIST":
                    return ExcelFormulaDistributions.NormalCumulative(n[0]);
                case "NORM.S.INV":
                case "NORMSINV":
                    return n[0] <= 0 || n[0] >= 1 ? double.NaN : ExcelFormulaDistributions.NormalInverse(n[0]);
                case "FISHER":
                    return FisherTransform(n[0]);
                case "FISHERINV":
                    return Math.Tanh(n[0]);
                case "PHI": {
                    const double MinimumNormalNumber = 2.2250738585072014E-308;
                    double density = ExcelFormulaDistributions.NormalDensity(n[0]);
                    return density < MinimumNormalNumber ? 0 : density;
                }
                case "GAUSS":
                    return ExcelFormulaDistributions.CenteredNormalProbability(n[0]);
                case "STANDARDIZE":
                    return n[2] <= 0 ? double.NaN : (n[0] - n[1]) / n[2];
            }

            // The t and chi-squared functions truncate their degrees of freedom.
            double degrees = Math.Truncate(n[1]);
            switch (function) {
                case "T.DIST":
                    if (degrees < 1) return double.NaN;
                    return n[2] != 0
                        ? ExcelFormulaDistributions.StudentCumulative(n[0], degrees)
                        : ExcelFormulaDistributions.StudentDensity(n[0], degrees);
                case "T.DIST.2T":
                    if (degrees < 1 || n[0] < 0) return double.NaN;
                    return 2 * ExcelFormulaDistributions.StudentTail(n[0], degrees);
                case "T.DIST.RT":
                    if (degrees < 1) return double.NaN;
                    double tail = ExcelFormulaDistributions.StudentTail(n[0], degrees);
                    return n[0] > 0 ? tail : 1 - tail;
                case "TDIST": {
                    double tails = Math.Truncate(n[2]);
                    if (degrees < 1 || n[0] < 0 || (tails != 1 && tails != 2)) return double.NaN;
                    return tails * ExcelFormulaDistributions.StudentTail(n[0], degrees);
                }
                case "T.INV":
                    if (degrees < 1 || n[0] <= 0 || n[0] >= 1) return double.NaN;
                    return ExcelFormulaDistributions.StudentInverse(n[0], degrees);
                case "T.INV.2T":
                case "TINV":
                    if (degrees < 1 || n[0] <= 0 || n[0] > 1) return double.NaN;
                    return n[0] == 1 ? 0 : -ExcelFormulaDistributions.StudentInverse(n[0] / 2, degrees);
            }

            if (degrees < 1 || degrees > 1e10) return double.NaN;
            switch (function) {
                case "CHISQ.DIST":
                    if (n[0] < 0) return double.NaN;
                    return n[2] != 0
                        ? ExcelFormulaDistributions.ChiSquaredCumulative(n[0], degrees)
                        : ExcelFormulaDistributions.ChiSquaredDensity(n[0], degrees);
                case "CHISQ.DIST.RT":
                case "CHIDIST":
                    return n[0] < 0 ? double.NaN : ExcelFormulaDistributions.ChiSquaredUpper(n[0], degrees);
                case "CHISQ.INV":
                    return n[0] < 0 || n[0] > 1 ? double.NaN : ExcelFormulaDistributions.ChiSquaredInverse(n[0], degrees);
                case "CHISQ.INV.RT":
                case "CHIINV":
                    return n[0] < 0 || n[0] > 1 ? double.NaN : ExcelFormulaDistributions.ChiSquaredUpperInverse(n[0], degrees);
                default:
                    return double.NaN;
            }
        }

        private static double FisherTransform(double value) {
            if (Math.Abs(value) >= 1) return double.NaN;
            double numerator = 1 + value;
            double denominator = 1 - value;
            // Excel rounds the positive ratio midpoint adjacent to one back to one.
            const double HalfUlpAtOne = 1.1102230246251565E-16;
            if (numerator == 1 && numerator - denominator == HalfUlpAtOne) return 0;
            return 0.5 * Math.Log(numerator / denominator);
        }
    }
}
