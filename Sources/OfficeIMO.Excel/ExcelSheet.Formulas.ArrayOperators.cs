namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private const int ArrayOperatorTextBudget = 32 * 1024 * 1024;

        private static ScalarExpressionNode? GetArrayPlan(string expression) {
            if (expression.Length > MaxSupportedFormulaLength) return null;
            ExcelFormulaSyntaxCache? cache = ExcelFormulaSyntaxCache.Current;
            if (cache == null) return ScalarExpressionCompiler.Compile(expression, allowArrayConstants: true);
            ExcelFormulaSyntaxCache.Entry entry = cache.Get(expression);
            if (!entry.HasArray) {
                entry.Array = ScalarExpressionCompiler.Compile(expression, allowArrayConstants: true);
                entry.HasArray = true;
            }
            return (ScalarExpressionNode?)entry.Array;
        }

        private static ScalarExpressionNode? GetArrayOperatorPlan(string expression, bool allowComparisons = false) {
            ScalarExpressionNode? plan = GetArrayPlan(expression);
            var unwrapped = plan;
            while (unwrapped?.Kind == ScalarExpressionNodeKind.Parentheses) unwrapped = unwrapped.Left;
            return (unwrapped?.Kind is ScalarExpressionNodeKind.Unary or ScalarExpressionNodeKind.Chain || unwrapped != plan)
                && SupportsArrayOperatorTree(plan!, allowComparisons) ? plan : null;
        }

        private static bool SupportsArrayOperatorTree(ScalarExpressionNode node, bool allowComparisons) {
            if (node.Left != null && !SupportsArrayOperatorTree(node.Left, allowComparisons)) return false;
            if (node.Steps == null) return true;
            foreach (ScalarExpressionStep step in node.Steps) {
                int precedence = ScalarFormulaParser.Precedence(step.Operator);
                if (precedence < 1 || (precedence == 1 && !allowComparisons)
                    || step.Right != null && !SupportsArrayOperatorTree(step.Right, allowComparisons)) return false;
            }
            return true;
        }

        private bool TryEvaluateArrayOperatorPlan(ScalarExpressionNode node, ref int budget, ref int textBudget,
            out FormulaArrayValue value, bool collapseAdditionNoise = false, int depth = 0) {
            value = null!;
            if (node.Kind == ScalarExpressionNodeKind.Parentheses)
                return TryEvaluateArrayOperatorPlan(node.Left!, ref budget, ref textBudget, out value, depth: depth);
            if (node.Kind == ScalarExpressionNodeKind.Unary) {
                if (!TryEvaluateArrayOperatorPlan(node.Left!, ref budget, ref textBudget, out FormulaArrayValue operand, depth: depth)
                    || operand.StoredValues.Length > budget) return false;
                budget -= operand.StoredValues.Length;
                value = ApplyArrayUnary(operand, node.Number);
                return true;
            }
            if (node.Kind == ScalarExpressionNodeKind.Chain) {
                if (!TryEvaluateArrayOperatorPlan(node.Left!, ref budget, ref textBudget, out value, depth: depth)) return false;
                ScalarExpressionStep[] steps = node.Steps!;
                for (int stepIndex = 0; stepIndex < steps.Length; stepIndex++) {
                    ScalarExpressionStep step = steps[stepIndex];
                    if (step.Operator == "%") {
                        if (value.StoredValues.Length > budget) return false;
                        budget -= value.StoredValues.Length;
                        value = ApplyArrayUnary(value, 0.01);
                        continue;
                    }
                    if (!TryEvaluateArrayOperatorPlan(step.Right!, ref budget, ref textBudget, out FormulaArrayValue right, depth: depth)
                        || !TryApplyArrayBinary(value, step.Operator, right, ref budget, ref textBudget, out value,
                            collapseAdditionNoise && stepIndex == steps.Length - 1, allowScalarTextTruncation: depth > 0)) return false;
                }
                return true;
            }

            FormulaArgumentValue constant;
            switch (node.Kind) {
                case ScalarExpressionNodeKind.Number:
                    constant = FormulaArgumentValue.FromNumber(node.Number);
                    break;
                case ScalarExpressionNodeKind.TextLiteral:
                    constant = new FormulaArgumentValue(null, node.Text);
                    break;
                case ScalarExpressionNodeKind.Error:
                    constant = FormulaArgumentValue.Error(node.Text!);
                    break;
                default:
                    if (!TryEvaluateArrayOperand(node.Text!, depth, out value)
                        || value.StoredValues.Length > budget) return false;
                    budget -= value.StoredValues.Length;
                    return true;
            }
            if (budget <= 0) return false;
            budget--;
            value = new FormulaArrayValue(1, 1, new[] { constant }, isScalarArgument: true);
            return true;
        }

        private FormulaArrayValue ApplyArrayUnary(FormulaArrayValue operand, double factor) {
            var values = new FormulaArgumentValue[operand.StoredValues.Length];
            for (int index = 0; index < values.Length; index++)
                values[index] = ScalarFormulaParser.NumericUnary(this, operand.StoredValues[index], factor);
            return new FormulaArrayValue(operand.Rows, operand.Columns, values, isScalarArgument: operand.IsScalarArgument);
        }

        private bool TryApplyArrayBinary(FormulaArrayValue left, string operation, FormulaArrayValue right,
            ref int budget, ref int textBudget, out FormulaArrayValue value, bool collapseAdditionNoise, bool allowScalarTextTruncation) {
            value = null!;
            int rows = Math.Max(left.Rows, right.Rows);
            int columns = Math.Max(left.Columns, right.Columns);
            if (!TryGetFormulaRangeCellCount(1, 1, rows, columns, out _)) return false;
            int storedRows = Math.Max(left.GetStoredRows(rows), right.GetStoredRows(rows));
            int count = storedRows * columns;
            if (count > budget) return false;
            budget -= count;

            var values = new FormulaArgumentValue[count];
            bool scalar = left.IsScalarArgument && right.IsScalarArgument;
            int index = 0;
            for (int row = 0; row < storedRows; row++) {
                for (int column = 0; column < columns; column++) {
                    if (!TryGetArrayOperatorOperand(left, row, column, out FormulaArgumentValue first)
                        || !TryGetArrayOperatorOperand(right, row, column, out FormulaArgumentValue second)) {
                        values[index++] = FormulaArgumentValue.Error("#N/A");
                        continue;
                    }
                    bool addition = false;
                    double a = 0, b = 0;
                    if (!ScalarFormulaParser.ApplyOperator(this, first, operation, second, out FormulaArgumentValue result,
                        ref addition, ref a, ref b, allowTextTruncation: allowScalarTextTruncation && scalar)) return false;
                    if (operation == "&" && !result.IsError && result.Text is string text) {
                        if (text.Length > textBudget) return false;
                        textBudget -= text.Length;
                    }
                    values[index++] = collapseAdditionNoise && addition && result.Number.HasValue
                        ? ScalarFormulaParser.CancelAdditionNoise(result, a, b) : result;
                }
            }

            value = new FormulaArrayValue(rows, columns, values, isScalarArgument: scalar);
            return true;
        }

        private static bool TryGetArrayOperatorOperand(FormulaArrayValue input, int row, int column, out FormulaArgumentValue value) {
            // A single row or column repeats across that dimension. Larger
            // dimensions only contribute values at their original positions.
            if (input.Rows == 1) row = 0;
            if (input.Columns == 1) column = 0;
            value = default;
            if (row >= input.Rows || column >= input.Columns) return false;
            value = input.At(row, column);
            return true;
        }
    }
}
