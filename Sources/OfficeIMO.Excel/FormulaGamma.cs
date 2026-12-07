namespace OfficeIMO.Excel {
    internal static class FormulaGamma {
        internal const double MinimumNormal = 2.2250738585072014e-308;
        private const double EulerConstant = 0.57721566490153286;
        private const double HalfZetaTwo = 0.82246703342411322;

        internal static double LogPositive(double x) {
            if (x <= 0) return double.NaN;
            double nearOne = x - 1;
            // These expansions avoid subtracting nearly equal Stirling terms at the two zeros.
            if (Math.Abs(nearOne) <= 1e-8) return nearOne * (-EulerConstant + nearOne * HalfZetaTwo);
            double nearTwo = x - 2;
            if (Math.Abs(nearTwo) <= 1e-8) return nearTwo * (1 - EulerConstant + nearTwo * (HalfZetaTwo - 0.5));
            return ExcelFormulaDistributions.LogGamma(x);
        }

        internal static double Evaluate(double x) {
            if (x > 0) return EvaluatePositive(x);
            if (!IsFinite(x) || x == Math.Truncate(x)) return double.NaN;
            // Reflection with sin(pi * x) reduced around the nearest integer to retain distance to a pole.
            double nearest = Math.Round(x);
            double sine = Math.Sin(Math.PI * (x - nearest));
            if (nearest % 2 != 0) sine = -sine;
            if (x > -1e-15) return Math.Exp(LogPositive(1 + x)) / x;
            double reflected = EvaluatePositive(1 - x);
            if (!double.IsInfinity(reflected)) return (Math.PI / sine) / reflected;
            double magnitude = Math.Exp(Math.Log(Math.PI / Math.Abs(sine)) - LogPositive(1 - x));
            return sine < 0 ? -magnitude : magnitude;
        }

        private static double EvaluatePositive(double x) {
            if (x >= 172) return double.PositiveInfinity;
            if (x < 1) return Math.Exp(LogPositive(1 + x)) / x;
            // Gamma(x+1) = x Gamma(x). Keep the product separate from the logarithm to retain
            // precision near the top of the representable range and exact small integer results.
            int steps = x > 2 ? (int)Math.Ceiling(x - 2) : 0;
            double reduced = x - steps;
            double product = Math.Exp(LogPositive(reduced));
            for (int step = 0; step < steps; step++) product *= reduced + step;
            return product;
        }

        private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
    }
}
