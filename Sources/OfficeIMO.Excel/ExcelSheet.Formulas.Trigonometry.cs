namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const double MinimumNormalTrigonometricNumber = 2.2250738585072014e-308;

        private static bool IsTrigonometryFunction(string function) => function is
            "SIN" or "COS" or "TAN" or "ASIN" or "ACOS" or "ATAN" or "ATAN2"
            or "COT" or "SEC" or "CSC" or "ACOT" or "SINH" or "COSH" or "TANH"
            or "ASINH" or "ACOSH" or "ATANH" or "COTH" or "SECH" or "CSCH" or "ACOTH";

        private bool TryEvaluateTrigonometry(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            bool twoCoordinates = function == "ATAN2";
            if (tokens.Count != (twoCoordinates ? 2 : 1)) return false;
            if (!TryFinancialScalar(tokens[0], out double first, out result) || result.IsError) return result.IsError;
            double second = 0;
            if (twoCoordinates && (!TryFinancialScalar(tokens[1], out second, out result) || result.IsError)) return result.IsError;

            // Excel has no subnormal worksheet numbers, including inputs produced by arithmetic.
            if (Math.Abs(first) < MinimumNormalTrigonometricNumber) first = 0;
            if (Math.Abs(second) < MinimumNormalTrigonometricNumber) second = 0;

            if (first == 0 && (function is "COT" or "CSC" or "COTH" or "CSCH" || (twoCoordinates && second == 0))) {
                result = FormulaArgumentValue.Error("#DIV/0!");
                return true;
            }
            double value = function switch {
                "SIN" or "COS" or "TAN" or "COT" or "SEC" or "CSC" => CircularTrigonometry(function, first),
                "ASIN" => Math.Asin(first),
                "ACOS" => InverseCosine(first),
                "ATAN" => Math.Atan(first),
                "ATAN2" => Math.Atan2(second == 0 ? 0 : second, first == 0 ? 0 : first),
                "ACOT" => Math.Atan2(1, first),
                "SINH" => Math.Abs(first) > Math.Log(double.MaxValue) ? double.NaN : Math.Sinh(first),
                "COSH" => Math.Abs(first) > Math.Log(double.MaxValue) ? double.NaN : Math.Cosh(first),
                "TANH" => Math.Tanh(first),
                "ASINH" => InverseHyperbolicSine(first),
                "ACOSH" => InverseHyperbolicCosine(first),
                "ATANH" => InverseHyperbolicTangent(first),
                "COTH" => 1 / Math.Tanh(first),
                "SECH" => 1 / Math.Cosh(first),
                "CSCH" => 1 / Math.Sinh(first),
                "ACOTH" => InverseHyperbolicCotangent(first),
                _ => double.NaN
            };
            if (Math.Abs(value) < MinimumNormalTrigonometricNumber) value = 0;
            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private static double InverseCosine(double value) {
            if (value < 0.5 || value > 1) return Math.PI / 2 - Math.Asin(value);
            // Excel subtracts the rounded arcsine from binary64 π/2. Derive the arcsine through a
            // half-angle near one so the result does not depend on the platform's rounding of asin(x).
            const double HalfPiTrailing = 6.123233995736766e-17;
            double complementaryAngle = 2 * Math.Asin(Math.Sqrt((1 - value) / 2));
            double arcsine = Math.PI / 2 - (complementaryAngle - HalfPiTrailing);
            return Math.PI / 2 - arcsine;
        }

        private static double CircularTrigonometry(string function, double angle) {
            const double CircularArgumentLimit = 1 << 27;
            if (Math.Abs(angle) >= CircularArgumentLimit) return double.NaN;

            // Saved Excel values agree with reduction using π/2 rounded to 64 significand bits.
            // The high part has 25 significant bits so its product is exact over this interval.
            const double halfPiHigh = 1.570796310901641845703125;
            const double halfPiLow = 1.5893254773553279479703093102216371335e-8;
            var quadrants = (int)Math.Round(angle / (Math.PI / 2));
            double remainder = (angle - quadrants * halfPiHigh) - quadrants * halfPiLow;
            double sine = Math.Sin(remainder);
            double cosine = Math.Cos(remainder);
            (sine, cosine) = (quadrants & 3) switch {
                1 => (cosine, -sine),
                2 => (-sine, -cosine),
                3 => (-cosine, sine),
                _ => (sine, cosine)
            };
            return function switch {
                "SIN" => sine,
                "COS" => cosine,
                "TAN" => sine / cosine,
                "COT" => cosine / sine,
                "SEC" => 1 / cosine,
                _ => 1 / sine
            };
        }

        private static double InverseHyperbolicSine(double value) {
            double magnitude = Math.Abs(value);
            double result = Math.Log(magnitude + Math.Sqrt(1 + magnitude * magnitude));
            return value < 0 ? -result : result;
        }

        private static double InverseHyperbolicCosine(double value) {
            if (value < 1) return double.NaN;
            return Math.Log(value + Math.Sqrt(value * value - 1));
        }

        private static double InverseHyperbolicTangent(double value) {
            double magnitude = Math.Abs(value);
            if (magnitude >= 1) return double.NaN;
            double result = ExcelFormulaDistributions.LogOnePlus(2 * magnitude / (1 - magnitude)) / 2;
            return value < 0 ? -result : result;
        }

        private static double InverseHyperbolicCotangent(double value) {
            double magnitude = Math.Abs(value);
            if (magnitude <= 1) return double.NaN;
            double result = ExcelFormulaDistributions.LogOnePlus(2 / (magnitude - 1)) / 2;
            return value < 0 ? -result : result;
        }
    }
}
