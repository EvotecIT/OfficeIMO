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
            int requiredParameters = function switch {
                "MAP" => tokens.Count - 1,
                "BYROW" or "BYCOL" => 1,
                _ => 2
            };
            if (!TryGetLambdaValue(callable, out FormulaLambda lambda) && !TryGetFunctionLambda(callable, requiredParameters, out lambda)) {
                if (!TryResolveFormulaArgument(callable, out FormulaArgumentValue qualified) || qualified.IsUnresolvedFormula) return false;
                array = ArrayError(qualified.IsError ? qualified.ErrorCode! : "#VALUE!");
                return true;
            }
            if (requiredParameters < lambda.RequiredParameters || requiredParameters > lambda.Parameters.Length) {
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

        /// <summary>Reads the bare name of a function, as SUM in BYROW(A1:B9,SUM), as a lambda that hands its parameters to it.</summary>
        private bool TryGetFunctionLambda(string token, int parameterCount, out FormulaLambda lambda) {
            lambda = null!;
            string name = token.Trim();
            bool stored = name.StartsWith("_xleta.", StringComparison.OrdinalIgnoreCase);
            if (stored) name = name.Substring(7);
            name = GetArrayFunctionName(name);
            if (!ExcelFormulaCapabilities.IsBuiltInFunction(name)
                || !stored && (TryGetLexicalValue(name, out _) || TryGetDefinedNameReference(GetFormulaDefinedNameCatalog(), name, out _, out _, out _))) return false;
            string[] parameters = Enumerable.Range(1, parameterCount)
                .Select(index => "argument" + index.ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray();
            lambda = new FormulaLambda(this, null, parameters, name + "(_xlpm." + string.Join(",_xlpm.", parameters) + ")");
            return true;
        }

        private bool TryEvaluateMap(IReadOnlyList<string> tokens, FormulaLambda lambda, int depth, out FormulaArrayValue output) {
            output = null!;
            var inputs = new FormulaLookupSource[tokens.Count - 1];
            int budget = MaxFormulaArrayCells;
            int rows = 0, columns = 0, commonRows = int.MaxValue, commonColumns = int.MaxValue;
            for (int index = 0; index < inputs.Length; index++) {
                if (!TryResolveLookupSource(tokens[index], ref budget, out FormulaLookupSource source,
                    preserveScalarValue: true, arrayDepth: depth + 1)) return false;
                rows = Math.Max(rows, source.Rows);
                columns = Math.Max(columns, source.Columns);
                commonRows = Math.Min(commonRows, source.Rows);
                commonColumns = Math.Min(commonColumns, source.Columns);
                inputs[index] = source;
            }
            if (!TryGetFormulaArrayCellCount(1, 1, rows, columns, out int count)) return false;
            var values = new FormulaArgumentValue[count];
            var parameters = new FormulaLexicalValue[inputs.Length];
            FormulaArgumentValue missing = FormulaArgumentValue.Error("#N/A");
            for (int row = 0; row < rows; row++) {
                for (int column = 0; column < columns; column++) {
                    int index = row * columns + column;
                    if (row >= commonRows || column >= commonColumns) {
                        values[index] = missing;
                        continue;
                    }
                    for (int input = 0; input < inputs.Length; input++) {
                        FormulaArgumentValue argument = inputs[input].At(row, column);
                        if (argument.IsUnresolvedFormula) return false;
                        parameters[input] = new FormulaLexicalValue(argument);
                    }
                    if (!TryInvokeLambdaElement(lambda, parameters, out values[index])) return false;
                }
            }
            output = new FormulaArrayValue(rows, columns, values);
            return true;
        }

        private bool TryEvaluateFold(bool scan, IReadOnlyList<string> tokens, FormulaLambda lambda, int depth,
            out FormulaArrayValue output) {
            output = null!;
            bool useFirstItem = string.IsNullOrWhiteSpace(tokens[0]);
            FormulaLexicalValue accumulator = default;
            if (!useFirstItem && !TryEvaluateLexicalBinding(tokens[0], depth, out accumulator)) return false;
            if (!TryEvaluateArrayValue(tokens[1], depth + 1, out FormulaArrayValue input, preserveScalarValue: true)) return false;
            var values = scan ? new FormulaArgumentValue[input.Length] : Array.Empty<FormulaArgumentValue>();
            if (useFirstItem) {
                accumulator = new FormulaLexicalValue(input.First);
                if (scan) values[0] = input.First;
            }
            var parameters = new FormulaLexicalValue[2];
            for (int index = useFirstItem ? 1 : 0; index < input.Length; index++) {
                parameters[0] = accumulator;
                parameters[1] = new FormulaLexicalValue(input.Values[index]);
                if (!TryInvokeLambda(lambda, parameters, arrayContext: true, out accumulator)) return false;
                if (scan) values[index] = accumulator.Array?.Length > 1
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
                if (!TryInvokeLambda(lambda, parameters, arrayContext: true, out FormulaLexicalValue evaluated)) return false;
                if (evaluated.Array?.Length > 1 || evaluated.Lambda != null) {
                    output = ArrayError("#CALC!");
                    return true;
                }
                values[sliceIndex] = evaluated.Scalar;
            }
            output = new FormulaArrayValue(byRow ? slices : 1, byRow ? 1 : slices, values);
            return true;
        }

        private bool TryEvaluateMakeArray(IReadOnlyList<string> tokens, FormulaLambda lambda, out FormulaArrayValue output) {
            output = null!;
            if (!TryGetLookupPositionArgument(tokens[0], out int rows, out FormulaArgumentValue rowError, requireInteger: true)
                || !TryGetLookupPositionArgument(tokens[1], out int columns, out FormulaArgumentValue columnError, requireInteger: true)) return false;
            if (rowError.IsError || columnError.IsError || rows < 1 || columns < 1) {
                output = ArrayError(rowError.ErrorCode ?? columnError.ErrorCode ?? "#VALUE!");
                return true;
            }
            if (!TryGetFormulaArrayCellCount(1, 1, rows, columns, out int count)) return false;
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
            value = evaluated.Array?.Length > 1 ? FormulaArgumentValue.Error("#CALC!") : evaluated.Scalar;
            return true;
        }
    }
}
