namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateCustomFormulaFunction(string formula, out FormulaArgumentValue result) {
            result = default;
            if (!ExcelFormulaExpressionParser.TryParseFunctionCall(formula, out ExcelFormulaFunctionCallSyntax? call)) {
                return false;
            }

            string functionName = call!.UpperName;
            if (!_excelDocument.Calculation.TryGetCustomFunction(functionName, out ExcelCustomFormulaFunction? function)
                || function == null
                || !TryResolveFormulaArguments(call.Arguments, out List<FormulaArgumentValue> arguments, coerceScalarValues: false,
                    keepBlankPositions: true)
                || arguments.Any(argument => argument.IsUnresolvedFormula)) {
                return false;
            }

            // Reference failures are resolved before invoking user code; the
            // callback must not receive an incomplete argument vector.
            if (_formulaReferenceError.IsError) { result = _formulaReferenceError; return true; }

            var customArguments = new ExcelFormulaValue[arguments.Count];
            for (int index = 0; index < arguments.Count; index++) {
                if (!TryConvertFormulaArgumentToCustomValue(arguments[index], out customArguments[index])) {
                    return false;
                }
            }

            var context = new ExcelCustomFormulaFunctionContext(
                _excelDocument,
                this,
                functionName,
                _formulaEvaluationCellReference);
            ExcelFormulaValue? customResult = function(context, customArguments);
            return customResult.HasValue && TryConvertCustomFormulaValue(customResult.Value, out result);
        }

        private static bool TryConvertFormulaArgumentToCustomValue(
            FormulaArgumentValue value,
            out ExcelFormulaValue result) {
            if (value.IsError) {
                string errorCode = (value.ErrorCode ?? "#VALUE!").Trim();
                if (errorCode.Length == 0 || errorCode.Length > 255 || errorCode[0] != '#'
                    || errorCode.Any(char.IsWhiteSpace)) {
                    result = default;
                    return false;
                }

                result = ExcelFormulaValue.FromError(errorCode);
                return true;
            }

            if (value.Number.HasValue) {
                double number = value.Number.Value;
                if (double.IsNaN(number) || double.IsInfinity(number)) {
                    result = default;
                    return false;
                }

                result = ExcelFormulaValue.FromNumber(number);
                return true;
            }

            result = value.Text == null
                ? ExcelFormulaValue.Blank
                : ExcelFormulaValue.FromText(value.Text);
            return true;
        }

        private static bool TryConvertCustomFormulaValue(ExcelFormulaValue value, out FormulaArgumentValue result) {
            switch (value.Kind) {
                case ExcelFormulaValueKind.Blank:
                    result = new FormulaArgumentValue(null, string.Empty);
                    return true;
                case ExcelFormulaValueKind.Number:
                    if (double.IsNaN(value.Number) || double.IsInfinity(value.Number)) {
                        result = default;
                        return false;
                    }

                    result = new FormulaArgumentValue(value.Number, InvariantNumberText.Get(value.Number));
                    return true;
                case ExcelFormulaValueKind.Text:
                    string text = value.Text ?? string.Empty;
                    if (ContainsXmlIllegalCustomText(text)) {
                        result = default;
                        return false;
                    }
                    result = new FormulaArgumentValue(null, text);
                    return true;
                case ExcelFormulaValueKind.Error:
                    if (string.IsNullOrWhiteSpace(value.Text) || ContainsXmlIllegalCustomText(value.Text!)) {
                        result = default;
                        return false;
                    }

                    result = FormulaArgumentValue.Error(value.Text!);
                    return true;
                default:
                    result = default;
                    return false;
            }
        }

        private static bool ContainsXmlIllegalCustomText(string text) {
            foreach (char character in text)
                if (character < ' ' && character != '\t' && character != '\n' && character != '\r'
                    || character == '\uFFFE' || character == '\uFFFF') return true;
            return false;
        }
    }
}
