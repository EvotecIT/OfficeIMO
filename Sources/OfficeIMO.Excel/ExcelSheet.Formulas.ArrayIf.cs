namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsConditionalArrayCall(string expression) =>
            ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)
            && GetArrayFunctionName(call!.Name) == "IF";

        private static FormulaArgumentValue CoerceIfCondition(FormulaArgumentValue value) {
            if (value.IsError) return value;
            if (!value.HasValue) return FormulaArgumentValue.Boolean(false);
            if (value.Number is double number) return FormulaArgumentValue.Boolean(number != 0);
            return bool.TryParse(value.Text, out bool logical)
                ? FormulaArgumentValue.Boolean(logical)
                : FormulaArgumentValue.Error("#VALUE!");
        }

        private bool TryEvaluateIfArray(string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count < 2 || tokens.Count > 3) return false;
            if (HasIntersectedCondition(tokens[0])) {
                using var ordinary = new FormulaArrayModeScope(FormulaArrayMode.Ordinary);
                return TryEvaluateIfArray(arguments, depth, out array);
            }
            if (!TryReadConditionalArrayOperand(tokens[0], depth, out FormulaArrayValue condition, isCondition: true)) return false;
            return TryEvaluateIfArray(tokens, condition, depth, out array);
        }

        private bool TryEvaluateIfArray(IReadOnlyList<string> tokens, FormulaArrayValue condition, int depth, out FormulaArrayValue array) {
            array = null!;
            string trueToken = tokens[1];
            string? falseToken = tokens.Count == 3 ? tokens[2] : null;
            if (condition.IsScalarArgument) {
                FormulaArgumentValue value = CoerceIfCondition(condition.First);
                if (value.IsError) { array = ConditionalScalar(value); return true; }
                return TryReadConditionalBranch(value.Number!.Value != 0 ? trueToken : falseToken, depth, out array);
            }

            var decisions = new FormulaArgumentValue[condition.StoredValues.Length];
            bool needsTrue = false, needsFalse = false;
            for (int index = 0; index < decisions.Length; index++) {
                FormulaArgumentValue value = decisions[index] = CoerceIfCondition(condition.StoredValues[index]);
                if (!value.IsError && value.Number!.Value == 0) needsFalse = true;
                if (!value.IsError && value.Number!.Value != 0) needsTrue = true;
            }
            FormulaArrayValue? whenTrue = null, whenFalse = null;
            if (needsTrue && !TryReadConditionalBranch(trueToken, depth, out whenTrue)
                || needsFalse && !TryReadConditionalBranch(falseToken, depth, out whenFalse)) return false;

            var trueShape = whenTrue == null ? GetInactiveConditionalShape(trueToken) : (whenTrue.Rows, whenTrue.Columns);
            var falseShape = whenFalse == null ? GetInactiveConditionalShape(falseToken) : (whenFalse.Rows, whenFalse.Columns);
            int rows = Math.Max(condition.Rows, Math.Max(trueShape.Rows, falseShape.Rows));
            int columns = Math.Max(condition.Columns, Math.Max(trueShape.Columns, falseShape.Columns));
            if ((long)rows * columns > MaxResolvedFormulaRangeCells) return false;
            var selection = new FormulaArrayValue(condition.Rows, condition.Columns, decisions);
            int storedRows = Math.Max(selection.GetStoredRows(rows),
                Math.Max(whenTrue?.GetStoredRows(rows) ?? 1, whenFalse?.GetStoredRows(rows) ?? 1));
            var results = new FormulaArgumentValue[storedRows * columns];
            for (int row = 0; row < storedRows; row++) {
                for (int column = 0; column < columns; column++) {
                    FormulaArgumentValue decision = ReadConditionalElement(selection, row, column);
                    if (decision.IsError) { results[row * columns + column] = decision; continue; }
                    FormulaArrayValue selected = (decision.Number!.Value != 0 ? whenTrue : whenFalse)!;
                    results[row * columns + column] = ReadConditionalElement(selected, row, column);
                }
            }
            array = new FormulaArrayValue(rows, columns, results);
            return true;
        }

        /// <summary>CHOOSE whose choices or index are arrays. An array index takes each element from the choice it numbers.</summary>
        private bool TryEvaluateChooseArray(string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count < 2 || HasIntersectedCondition(tokens[0])
                || !TryReadConditionalArrayOperand(tokens[0], depth, out FormulaArrayValue selector, isCondition: true)) return false;
            var choices = new FormulaArrayValue?[tokens.Count];
            var decisions = new FormulaArgumentValue[selector.StoredValues.Length];
            int rows = selector.Rows, columns = selector.Columns;
            for (int index = 0; index < decisions.Length; index++) {
                FormulaArgumentValue number = selector.StoredValues[index];
                number = number.IsBoolean ? FormulaArgumentValue.FromNumber(number.Number!.Value) : ConvertFormulaValue(number);
                if (!number.IsError && number.Number is not (>= 1 and < 255)) number = FormulaArgumentValue.Error("#VALUE!");
                int choice = number.IsError ? 0 : (int)number.Number!.Value;
                if (choice >= tokens.Count) number = FormulaArgumentValue.Error("#VALUE!");
                decisions[index] = number.IsError ? number : FormulaArgumentValue.FromNumber(choice);
                if (number.IsError || choices[choice] != null) continue;
                if (!TryReadConditionalBranch(tokens[choice], depth, out FormulaArrayValue values)) return false;
                if (selector.IsScalarArgument) { array = values; return true; }
                choices[choice] = values;
                rows = Math.Max(rows, values.Rows);
                columns = Math.Max(columns, values.Columns);
            }
            if (selector.IsScalarArgument) { array = ConditionalScalar(decisions[0]); return true; }
            if ((long)rows * columns > MaxResolvedFormulaRangeCells) return false;
            var selection = new FormulaArrayValue(selector.Rows, selector.Columns, decisions);
            int storedRows = selection.GetStoredRows(rows);
            foreach (FormulaArrayValue? choice in choices) storedRows = Math.Max(storedRows, choice?.GetStoredRows(rows) ?? 1);
            var results = new FormulaArgumentValue[storedRows * columns];
            for (int row = 0; row < storedRows; row++) {
                for (int column = 0; column < columns; column++) {
                    FormulaArgumentValue decision = ReadConditionalElement(selection, row, column);
                    results[row * columns + column] = decision.IsError ? decision
                        : ReadConditionalElement(choices[(int)decision.Number!.Value]!, row, column);
                }
            }
            array = new FormulaArrayValue(rows, columns, results);
            return true;
        }

        private bool TryReadConditionalBranch(string? token, int depth, out FormulaArrayValue array) {
            if (token == null) { array = ConditionalScalar(FormulaArgumentValue.Boolean(false)); return true; }
            if (string.IsNullOrWhiteSpace(token)) { array = ConditionalScalar(FormulaArgumentValue.FromNumber(0)); return true; }
            return TryReadConditionalArrayOperand(token, depth, out array);
        }

        private (int Rows, int Columns) GetInactiveConditionalShape(string? token) {
            if (string.IsNullOrWhiteSpace(token)) return (1, 1);
            // An unused branch contributes an explicit array or range's dimensions.
            // Literal dimensions can be determined without reading branch values.
            int budget = MaxResolvedFormulaRangeCells;
            if (token!.TrimStart().StartsWith("{", StringComparison.Ordinal)
                && TryResolveFormulaArrayConstant(token, ref budget, out FormulaArrayValue array)) return (array.Rows, array.Columns);
            if (TryParseQualifiedFormulaRange(token, out _, out int top, out int left, out int bottom, out int right))
                return (bottom - top + 1, right - left + 1);
            return (1, 1);
        }

        private bool TryReadConditionalArrayOperand(string token, int depth, out FormulaArrayValue array,
            bool isCondition = false) {
            FormulaArgumentValue previous = _formulaReferenceError;
            _formulaReferenceError = default;
            try {
                if (!(isCondition ? TryEvaluateArrayOperand(token, depth + 1, out array)
                        : TryEvaluateArrayValue(token, depth + 1, out array, preserveScalarValue: true))
                    || array.StoredValues.Any(value => value.IsUnresolvedFormula)) return false;
                if (_formulaReferenceError.IsError) array = ConditionalScalar(_formulaReferenceError);
                return true;
            } finally {
                _formulaReferenceError = previous;
            }
        }

        private static FormulaArgumentValue ReadConditionalElement(FormulaArrayValue array, int row, int column) =>
            TryGetArrayOperatorOperand(array, row, column, out FormulaArgumentValue value) ? value : FormulaArgumentValue.Error("#N/A");

        private static FormulaArrayValue ConditionalScalar(FormulaArgumentValue value) =>
            new FormulaArrayValue(1, 1, new[] { value }, isScalarArgument: true);
    }
}
