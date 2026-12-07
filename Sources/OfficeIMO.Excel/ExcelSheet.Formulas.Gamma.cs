using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsGammaFunction(string function) => function is "GAMMA" or "GAMMALN" or "GAMMALN.PRECISE";

        private bool TryEvaluateGammaValue(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 1 || !TryResolveFormulaValueArgument(tokens[0], out FormulaArgumentValue operand)) return false;
            result = EvaluateGammaValue(function, operand);
            return true;
        }

        private bool TryEvaluateGammaArray(string function, string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 1 || !TryEvaluateArrayValue(tokens[0], depth + 1, out FormulaArrayValue operand,
                preserveScalarValue: true)) return false;
            var results = new FormulaArgumentValue[operand.Values.Length];
            for (int i = 0; i < results.Length; i++) results[i] = EvaluateGammaValue(function, operand.Values[i]);
            array = new FormulaArrayValue(operand.Rows, operand.Columns, results, isScalarArgument: operand.IsScalarArgument);
            return true;
        }

        private static FormulaArgumentValue EvaluateGammaValue(string function, FormulaArgumentValue operand) {
            if (operand.IsError) return operand;
            double number = 0;
            if (operand.HasValue) {
                if (operand.Number.HasValue && operand.SourceCellKind != ExcelCellDataKind.Text) {
                    number = operand.Number.Value;
                } else if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(operand.Text, NumberStyles.Float,
                    CultureInfo.InvariantCulture, out number)) {
                    return FormulaArgumentValue.Error("#VALUE!");
                }
            }

            if (Math.Abs(number) < FormulaGamma.MinimumNormal) number = 0;
            double outcome = function == "GAMMA" ? FormulaGamma.Evaluate(number) : FormulaGamma.LogPositive(number);
            if (!IsFinite(outcome)) return FormulaArgumentValue.Error("#NUM!");
            return FormulaArgumentValue.FromNumber(Math.Abs(outcome) < FormulaGamma.MinimumNormal ? 0 : outcome);
        }
    }
}
