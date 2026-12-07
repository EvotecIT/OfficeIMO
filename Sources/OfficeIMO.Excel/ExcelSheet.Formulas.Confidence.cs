namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Returns the two-sided margin of error for a normal or Student distribution.</summary>
        private bool TryEvaluateConfidence(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 3) return false;
            if (!TryReadConfidenceOperand(tokens[0], out double alpha, out result) || result.IsError) return result.IsError;
            if (!TryReadConfidenceOperand(tokens[1], out double standardDeviation, out result) || result.IsError) return result.IsError;
            if (!TryReadConfidenceOperand(tokens[2], out double sampleSize, out result) || result.IsError) return result.IsError;

            sampleSize = Math.Truncate(sampleSize);
            if (alpha <= 0 || alpha >= 1 || standardDeviation <= 0 || sampleSize < 1) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            bool student = function == "CONFIDENCE.T";
            if (student && sampleSize == 1) {
                result = FormulaArgumentValue.Error("#DIV/0!");
                return true;
            }

            double criticalValue;
            try {
                if (!student) {
                    // Excel forms the upper probability for CONFIDENCE.NORM, even when it rounds to one.
                    double probability = 1 - alpha / 2;
                    double offset = probability - 0.5;
                    criticalValue = offset < 1e-8 ? offset / ExcelFormulaDistributions.NormalDensity(0)
                        : ExcelFormulaDistributions.NormalInverse(probability);
                } else if (sampleSize == 2) {
                    // A Student distribution with one degree of freedom is Cauchy.
                    const double HalfPiTrailing = 6.1257422745431e-17;
                    double angle = alpha * (Math.PI / 2);
                    criticalValue = alpha <= 0.5 ? 1 / Math.Tan(angle)
                        : Math.Tan((Math.PI / 2 - angle) + HalfPiTrailing);
                } else if (alpha >= 1 - 1e-8) {
                    // Integrate the density at zero locally, retaining probability lost by subtracting two CDFs.
                    criticalValue = (1 - alpha) / 2 / ExcelFormulaDistributions.StudentDensity(0, sampleSize - 1);
                } else if (sampleSize >= 1e8) {
                    // Expand the Student quantile about its normal limit at large degrees of freedom.
                    double degrees = sampleSize - 1;
                    double z = -ExcelFormulaDistributions.NormalInverse(alpha / 2);
                    double squared = z * z;
                    criticalValue = z + z * (squared + 1) / (4 * degrees)
                        + z * ((5 * squared + 16) * squared + 3) / (96 * degrees * degrees);
                } else {
                    criticalValue = -ExcelFormulaDistributions.StudentInverse(alpha / 2, sampleSize - 1);
                }
            } catch (ExcelFormulaDistributions.NonConvergenceException) {
                result = FormulaArgumentValue.Error("#N/A");
                return true;
            }
            double margin = criticalValue * standardDeviation / Math.Sqrt(sampleSize);
            if (double.IsInfinity(margin)) margin = criticalValue / Math.Sqrt(sampleSize) * standardDeviation;
            result = IsFinite(margin) ? FormulaArgumentValue.FromNumber(margin) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private bool TryReadConfidenceOperand(string token, out double value, out FormulaArgumentValue error) {
            if (!string.IsNullOrWhiteSpace(token)) return TryFinancialScalar(token, out value, out error);
            value = 0;
            error = default;
            return true;
        }
    }
}
