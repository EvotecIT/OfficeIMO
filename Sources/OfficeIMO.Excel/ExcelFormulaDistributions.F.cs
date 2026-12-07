namespace OfficeIMO.Excel;

internal static partial class ExcelFormulaDistributions {
    /// <summary>Evaluates the density or a cumulative tail of the Fisher–Snedecor distribution.</summary>
    internal static double FDistribution(double x, double numeratorDegrees, double denominatorDegrees, bool cumulative, bool upper) {
        double a = numeratorDegrees / 2;
        double b = denominatorDegrees / 2;
        if (x == 0) return cumulative ? (upper ? 1 : 0) : a == 1 ? 1 : a > 1 ? 0 : double.NaN;
        if (cumulative && x == 1 && a == b) return 0.5;

        // The odds under the beta substitution are (d1 / d2) * x. Work with the smaller
        // odds first so the small tail is still available when the other one rounds to one.
        double odds = x * (numeratorDegrees / denominatorDegrees);
        double argument, complement, logArgument, logComplement;
        if (odds <= 1) {
            logComplement = -LogOnePlus(odds);
            logArgument = (odds == 0 ? Math.Log(x) + Math.Log(numeratorDegrees) - Math.Log(denominatorDegrees) : Math.Log(odds)) + logComplement;
            argument = odds / (1 + odds);
            complement = 1 / (1 + odds);
        } else {
            double inverse = double.IsPositiveInfinity(odds) ? (denominatorDegrees / numeratorDegrees) / x : 1 / odds;
            logArgument = -LogOnePlus(inverse);
            logComplement = Math.Log(inverse) + logArgument;
            argument = 1 / (1 + inverse);
            complement = inverse / (1 + inverse);
        }
        double logPower = LogBetaPower(argument, logArgument, logComplement, a, b);
        if (!cumulative) return Math.Exp(logPower - Math.Log(x));
        double prefix = Math.Exp(logPower);
        if (b >= 1e6 && a < 15 && argument * b < 2 * (a + 1)) {
            // Near the mean with unequal degrees, the smaller beta argument carries the usable precision.
            double left = prefix * BetaContinuedFraction(argument, a, b) / a;
            return upper ? 1 - left : left;
        }
        if (a >= 1e6 && b < 15 && complement * a < 2 * (b + 1)) {
            double right = prefix * BetaContinuedFraction(complement, b, a) / b;
            return upper ? right : 1 - right;
        }
        return upper ? RegularizedBeta(complement, argument, b, a, prefix)
            : RegularizedBeta(argument, complement, a, b, prefix);
    }

    /// <summary>Returns the quantile of the selected F distribution tail.</summary>
    internal static double FInverse(double probability, double numeratorDegrees, double denominatorDegrees, bool upper) {
        if (probability == (upper ? 1 : 0)) return 0;
        if (probability == (upper ? 0 : 1)) return double.NaN;
        if (probability == 0.5 && numeratorDegrees == denominatorDegrees) return 1;

        double a = numeratorDegrees / 2;
        double b = denominatorDegrees / 2;
        if (Math.Max(a, b) >= 1e6 && Math.Min(a, b) < 15 && probability >= 0.01 && probability <= 0.99) {
            // With unequal degrees, the ratio approaches a scaled chi-squared variable or its reciprocal.
            // Its quantile gives a tight first bracket while the F tail still supplies the final root.
            double guess = a > b
                ? denominatorDegrees / (upper ? ChiSquaredInverse(probability, denominatorDegrees)
                    : ChiSquaredUpperInverse(probability, denominatorDegrees))
                : (upper ? ChiSquaredUpperInverse(probability, numeratorDegrees)
                    : ChiSquaredInverse(probability, numeratorDegrees)) / numeratorDegrees;
            double lower = guess * 0.99;
            double higher = guess * 1.01;
            double target = upper ? -probability : probability;
            double Cumulative(double x) => (upper ? -1 : 1)
                * FDistribution(x, numeratorDegrees, denominatorDegrees, cumulative: true, upper: upper);
            if (Cumulative(lower) < target && Cumulative(higher) > target) {
                return SolveIncreasing(Cumulative,
                    x => FDistribution(x, numeratorDegrees, denominatorDegrees, cumulative: false, upper: upper),
                    target, guess, lower, higher);
            }
        }

        // Invert the smaller beta tail before converting the resulting odds to an F statistic.
        bool complement = upper == (probability <= 0.5);
        double tail = Math.Min(probability, 1 - probability);
        double beta = complement ? BetaInverse(tail, b, a) : BetaInverse(tail, a, b);
        double odds = complement ? (1 - beta) / beta : beta / (1 - beta);
        return odds * (denominatorDegrees / numeratorDegrees);
    }
}
