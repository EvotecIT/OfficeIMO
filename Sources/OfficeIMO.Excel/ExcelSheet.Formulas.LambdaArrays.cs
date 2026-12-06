namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsLambdaArrayFunction(string name) => name is "MAP" or "REDUCE" or "SCAN" or "BYROW" or "BYCOL" or "MAKEARRAY";

        private bool TryEvaluateLambdaArrayFunction(string function, string arguments, int depth, out FormulaArrayValue array) {
            FormulaEvaluationGuardState guard = BeginLambdaArguments();
            try { return TryEvaluateLambdaArrayFunctionCore(function, arguments, depth, out array); }
            finally { guard.LambdaArgumentsDepth--; }
        }

        private bool TryEvaluateLambdaArrayFunctionCore(string function, string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            var tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            int minimum = function is "REDUCE" or "SCAN" or "MAKEARRAY" ? 3 : 2;
            if (tokens.Count < minimum || (function != "MAP" && tokens.Count != minimum)) return false;
            string callable = tokens[tokens.Count - 1];
            if (!TryGetLambdaValue(callable, out FormulaLambda lambda)) {
                if (!TryResolveFormulaArgument(callable, out FormulaArgumentValue qualified) || qualified.IsUnresolvedFormula) return false;
                array = ArrayError(qualified.IsError ? qualified.ErrorCode! : "#VALUE!");
                return true;
            }
            int requiredParameters = function switch {
                "MAP" => tokens.Count - 1,
                "BYROW" or "BYCOL" => 1,
                _ => 2
            };
            if (lambda.Parameters.Length != requiredParameters) {
                array = ArrayError("#VALUE!");
                return true;
            }
            return function switch {
                "MAP" => TryEvaluateMap(tokens, lambda, depth, out array),
                "REDUCE" or "SCAN" => TryEvaluateFold(function == "SCAN", tokens, lambda, depth, out array),
                "MAKEARRAY" => TryEvaluateMakeArray(tokens, lambda, out array),
                _ => TryEvaluateByAxis(function == "BYROW", tokens[0], lambda, depth, out array)
            };
        }

        private bool TryEvaluateMap(IReadOnlyList<string> tokens, FormulaLambda lambda, int depth, out FormulaArrayValue output) {
            output = null!;
            var inputs = new FormulaArrayValue[lambda.Parameters.Length];
            int budget = MaxResolvedFormulaRangeCells;
            for (int index = 0; index < inputs.Length; index++) {
                if (!TryEvaluateArrayValue(tokens[index], depth + 1, out FormulaArrayValue array, preserveScalarValue: true)
                    || array.Values.Length > budget) return false;
                if (index > 0 && (array.Rows != inputs[0].Rows || array.Columns != inputs[0].Columns)) return false;
                budget -= array.Values.Length;
                inputs[index] = array;
            }
            var values = new FormulaArgumentValue[inputs[0].Values.Length];
            var parameters = new FormulaLexicalValue[inputs.Length];
            for (int index = 0; index < values.Length; index++) {
                for (int input = 0; input < inputs.Length; input++)
                    parameters[input] = new FormulaLexicalValue(inputs[input].Values[index]);
                if (!TryInvokeLambdaElement(lambda, parameters, out values[index])) return false;
            }
            output = new FormulaArrayValue(inputs[0].Rows, inputs[0].Columns, values);
            return true;
        }

        private bool TryEvaluateFold(bool scan, IReadOnlyList<string> tokens, FormulaLambda lambda, int depth,
            out FormulaArrayValue output) {
            output = null!;
            bool useFirstItem = string.IsNullOrWhiteSpace(tokens[0]);
            FormulaLexicalValue accumulator = default;
            if (!useFirstItem && !TryEvaluateLexicalBinding(tokens[0], depth, out accumulator)) return false;
            if (!TryEvaluateArrayValue(tokens[1], depth + 1, out FormulaArrayValue input, preserveScalarValue: true)) return false;
            var values = scan ? new FormulaArgumentValue[input.Values.Length] : Array.Empty<FormulaArgumentValue>();
            if (useFirstItem) {
                accumulator = new FormulaLexicalValue(input.Values[0]);
                if (scan) values[0] = input.Values[0];
            }
            var parameters = new FormulaLexicalValue[2];
            for (int index = useFirstItem ? 1 : 0; index < input.Values.Length; index++) {
                parameters[0] = accumulator;
                parameters[1] = new FormulaLexicalValue(input.Values[index]);
                if (!TryInvokeLambda(lambda, parameters, arrayContext: true, out accumulator)) return false;
                if (scan) values[index] = accumulator.Array?.Values.Length > 1
                    ? FormulaArgumentValue.Error("#CALC!") : accumulator.Scalar;
            }
            output = scan ? new FormulaArrayValue(input.Rows, input.Columns, values)
                : accumulator.Array ?? new FormulaArrayValue(1, 1, new[] { accumulator.Scalar });
            return true;
        }

        private bool TryEvaluateByAxis(bool byRow, string expression, FormulaLambda lambda, int depth, out FormulaArrayValue output) {
            output = null!;
            if (!TryEvaluateArrayValue(expression, depth + 1, out FormulaArrayValue input, preserveScalarValue: true)) return false;
            int slices = byRow ? input.Rows : input.Columns, length = byRow ? input.Columns : input.Rows;
            var values = new FormulaArgumentValue[slices];
            var parameters = new FormulaLexicalValue[1];
            for (int sliceIndex = 0; sliceIndex < slices; sliceIndex++) {
                var slice = new FormulaArgumentValue[length];
                for (int index = 0; index < length; index++)
                    slice[index] = input.Values[byRow ? sliceIndex * input.Columns + index : index * input.Columns + sliceIndex];
                var selected = new FormulaArrayValue(byRow ? 1 : length, byRow ? length : 1, slice);
                parameters[0] = new FormulaLexicalValue(length == 1 ? slice[0] : default, selected);
                if (!TryInvokeLambdaElement(lambda, parameters, out values[sliceIndex])) return false;
            }
            output = new FormulaArrayValue(byRow ? slices : 1, byRow ? 1 : slices, values);
            return true;
        }

        private bool TryEvaluateMakeArray(IReadOnlyList<string> tokens, FormulaLambda lambda, out FormulaArrayValue output) {
            output = null!;
            if (!TryGetLookupPositionArgument(tokens[0], out int rows, out FormulaArgumentValue rowError)
                || !TryGetLookupPositionArgument(tokens[1], out int columns, out FormulaArgumentValue columnError)) return false;
            if (rowError.IsError || columnError.IsError || rows < 1 || columns < 1) {
                output = ArrayError(rowError.ErrorCode ?? columnError.ErrorCode ?? "#VALUE!");
                return true;
            }
            if (!TryGetFormulaRangeCellCount(1, 1, rows, columns, out int count)) return false;
            var values = new FormulaArgumentValue[count];
            var parameters = new FormulaLexicalValue[2];
            int index = 0;
            for (int row = 1; row <= rows; row++) {
                parameters[0] = new FormulaLexicalValue(FormulaArgumentValue.FromNumber(row));
                for (int column = 1; column <= columns; column++) {
                    parameters[1] = new FormulaLexicalValue(FormulaArgumentValue.FromNumber(column));
                    if (!TryInvokeLambdaElement(lambda, parameters, out values[index++])) return false;
                }
            }
            output = new FormulaArrayValue(rows, columns, values);
            return true;
        }

        private bool TryInvokeLambdaElement(FormulaLambda lambda, IReadOnlyList<FormulaLexicalValue> parameters,
            out FormulaArgumentValue value) {
            value = default;
            if (!TryInvokeLambda(lambda, parameters, arrayContext: true, out FormulaLexicalValue evaluated)) return false;
            value = evaluated.Array?.Values.Length > 1 ? FormulaArgumentValue.Error("#CALC!") : evaluated.Scalar;
            return true;
        }
    }
}
