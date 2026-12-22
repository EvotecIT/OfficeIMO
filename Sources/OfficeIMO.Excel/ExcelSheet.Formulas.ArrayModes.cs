namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// How Excel evaluates a range where one value is expected. A formula entered normally takes the range's cell in
        /// the formula's own row or column. One entered as an array formula calculates every element, and so does the
        /// argument of a function that takes arrays, except for the conditional functions in it.
        /// </summary>
        private enum FormulaArrayMode : byte { Ordinary, ArrayArgument, ArrayFormula }

        // Formulas are evaluated on the calling thread, across the sheets their references and names reach.
        [ThreadStatic]
        private static FormulaArrayMode t_formulaArrayMode;

        /// <summary>Selects how ranges are evaluated until it is disposed.</summary>
        private readonly ref struct FormulaArrayModeScope {
            private readonly FormulaArrayMode _previous;
            internal FormulaArrayModeScope(FormulaArrayMode mode) { _previous = t_formulaArrayMode; t_formulaArrayMode = mode; }
            public void Dispose() => t_formulaArrayMode = _previous;
        }

        /// <summary>The mode a function gives all its arguments when the formula around it is an ordinary one.</summary>
        private static FormulaArrayMode GetArgumentArrayMode(ExcelFormulaFunctionCallSyntax call) =>
            // The byte holds the mode plus one; zero means it is not looked up yet.
            (FormulaArrayMode)((call.ArgumentArrayMode != 0 ? call.ArgumentArrayMode
                : call.ArgumentArrayMode = (byte)(GetArgumentArrayMode(call.UpperName) + 1)) - 1);

        /// <inheritdoc cref="GetArgumentArrayMode(ExcelFormulaFunctionCallSyntax)"/>
        private static FormulaArrayMode GetArgumentArrayMode(string function) {
            switch (function) {
                case "SUMPRODUCT": case "MODE": case "MODE.SNGL": case "MODE.MULT": case "SUMXMY2": case "SUMX2MY2": case "SUMX2PY2":
                case "CORREL": case "COVAR": case "COVARIANCE.P": case "COVARIANCE.S": case "PEARSON": case "RSQ":
                case "SLOPE": case "INTERCEPT": case "STEYX": case "FREQUENCY": case "MMULT": case "MDETERM": case "MINVERSE":
                case "CHITEST": case "CHISQ.TEST": case "FTEST": case "F.TEST": case "TTEST": case "T.TEST":
                case "PROB": case "LOOKUP": case "AGGREGATE":
                    return FormulaArrayMode.ArrayArgument;
                case "TRANSPOSE": case "LINEST": case "LOGEST": case "TREND": case "GROWTH":
                    return FormulaArrayMode.Ordinary;
                case "LET":
                    return FormulaArrayMode.ArrayFormula;
                default:
                    // Excel saves the functions that came with dynamic arrays in array formulas.
                    return IsLambdaArrayFunction(function) || IsGroupAggregationFunction(function) || ExcelFormulaCapabilities.IsArrayFunction(function)
                        ? FormulaArrayMode.ArrayFormula : FormulaArrayMode.Ordinary;
            }
        }

        /// <summary>
        /// Whether a function in an ordinary formula was given a calculation over ranges where it reads a whole range.
        /// Whether Excel calculates every element there depends on the function, so the formula stays uncalculated.
        /// </summary>
        private bool HasUnsettledArrayArgument(string function, string arguments) {
            if (t_formulaArrayMode == FormulaArrayMode.ArrayFormula) return false;
            if (t_formulaArrayMode == FormulaArrayMode.ArrayArgument)
                return function is "VLOOKUP" or "HLOOKUP" && YieldsArray(SplitFormulaArguments(arguments, preserveEmpty: true)[0]);
            int first, last;
            switch (function) {
                case "MATCH": case "VLOOKUP": case "HLOOKUP": case "XMATCH": case "FVSCHEDULE":
                    first = last = 1;
                    break;
                case "XLOOKUP": case "FORECAST": case "FORECAST.LINEAR":
                    first = 1;
                    last = 2;
                    break;
                case "LARGE": case "SMALL": case "QUARTILE": case "QUARTILE.INC": case "QUARTILE.EXC":
                case "PERCENTILE": case "PERCENTILE.INC": case "PERCENTILE.EXC":
                case "PERCENTRANK": case "PERCENTRANK.INC": case "PERCENTRANK.EXC":
                case "TRIMMEAN": case "ZTEST": case "Z.TEST": case "IRR": case "MIRR":
                    first = last = 0;
                    break;
                case "LINEST": case "LOGEST": case "TREND": case "GROWTH": case "XIRR": case "XNPV":
                    first = 0;
                    last = 2;
                    break;
                case "SERIESSUM": case "NETWORKDAYS.INTL":
                    first = last = 3;
                    break;
                default:
                    return false;
            }
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            for (int index = first; index <= last && index < tokens.Count; index++)
                if (LosesArray(tokens[index])) return true;
            return false;
        }

        /// <summary>Whether an expression gives an array in an array formula but one value in an ordinary one.</summary>
        private bool LosesArray(string expression) {
            if (YieldsArray(expression)) return false;
            using var arrayFormula = new FormulaArrayModeScope(FormulaArrayMode.ArrayFormula);
            return YieldsArray(expression);
        }

        /// <summary>
        /// Whether a conditional function in the argument of a function that takes arrays has a condition calculated over
        /// ranges. SUMPRODUCT(IF(A1:A3>1,B1:B3)) needs an array formula in Excel, while an array constant works in any.
        /// </summary>
        private bool HasUnsettledCondition(string condition) {
            if (t_formulaArrayMode != FormulaArrayMode.ArrayArgument || !YieldsArray(condition)) return false;
            using var ordinary = new FormulaArrayModeScope(FormulaArrayMode.Ordinary);
            return !OperandYieldsArray(condition, 0);
        }

        /// <summary>
        /// Calculates a function of an ordinary formula whose value arguments are ranges from the cells beside the formula.
        /// </summary>
        private bool TryEvaluateIntersectedCall(ExcelFormulaFunctionCallSyntax call, out FormulaArgumentValue result) {
            result = default;
            if (t_formulaArrayMode != FormulaArrayMode.Ordinary || _formulaEvaluationGuardState?.Suspended != null) return false;
            string function = GetArrayFunctionName(call.Name);
            IReadOnlyList<string> tokens = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
            bool anyRange = false;
            for (int index = 0; index < tokens.Count && !anyRange; index++)
                anyRange = IsElementwiseArgument(function, index) && MayBeRange(tokens[index]) && YieldsArray(tokens[index])
                    && !OperandYieldsArray(tokens[index], 0);
            if (!anyRange || !TryEvaluateElementwiseCall(call.Name, function, tokens, 0, out FormulaArrayValue array) || array.Length != 1) return false;
            result = array.First;
            return true;
        }

        /// <summary>Evaluates a formula cell that is not an array formula. A range as the whole formula gives one of its cells.</summary>
        private bool TryEvaluateOrdinaryFormula(string formula, out FormulaArgumentValue result) =>
            TryEvaluateFormulaValue(formula, out result)
            || _formulaEvaluationGuardState?.Suspended == null && TryIntersectRange(formula.TrimStart().TrimStart('='), out result, out _);

        /// <summary>Evaluates an operand that takes one value, so a range in an ordinary formula gives one of its cells.</summary>
        private bool TryEvaluateArrayOperand(string expression, int depth, out FormulaArrayValue array) {
            if (t_formulaArrayMode == FormulaArrayMode.Ordinary
                && TryIntersectRange(expression, out FormulaArgumentValue value, out bool isRange) | isRange) {
                array = new FormulaArrayValue(1, 1, new[] { value }, isScalarArgument: true);
                return !value.IsUnresolvedFormula;
            }
            array = null!;
            return !HasUnsettledOperand(expression) && TryEvaluateArrayValue(expression, depth, out array, preserveScalarValue: true);
        }

        /// <summary>
        /// Whether an operand of an ordinary formula is an IF over calculated elements. Excel tests every element when the
        /// IF is a function's whole argument, but not always when an operator or another function stands between them.
        /// </summary>
        private bool HasUnsettledOperand(string expression) {
            if (t_formulaArrayMode != FormulaArrayMode.Ordinary
                || !ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)
                || GetArrayFunctionName(call!.Name) != "IF") return false;
            string condition = SplitFormulaArguments(call.Arguments, preserveEmpty: true)[0];
            return !IsRangeOperand(condition.Trim()) && OperandYieldsArray(condition, 0);
        }

        /// <summary>
        /// Reads the cell of a range that shares the formula's row or column, or <c>#VALUE!</c> when none does.
        /// <paramref name="isRange"/> is set for every range of several cells, including a block of rows and columns, which
        /// is left uncalculated: Excel gives <c>#VALUE!</c> for most of them, but not for all.
        /// </summary>
        private bool TryIntersectRange(string expression, out FormulaArgumentValue value, out bool isRange) {
            value = FormulaArgumentValue.UnresolvedFormula();
            isRange = false;
            if (!MayBeRange(expression) || _formulaEvaluationCellReference == null
                || !TryParseCellReference(_formulaEvaluationCellReference, out int row, out int column)
                || !TryResolveFormulaRangeReferenceWithError(expression, out ExcelSheet sheet,
                    out int r1, out int c1, out int r2, out int c2, out _)
                || r1 == r2 && c1 == c2) return false;
            isRange = true;
            if (c1 == c2) value = row >= r1 && row <= r2 ? ResolveFormulaDependency(sheet, row, c1) : FormulaArgumentValue.Error("#VALUE!");
            else if (r1 == r2) value = column >= c1 && column <= c2 ? ResolveFormulaDependency(sheet, r1, column) : FormulaArgumentValue.Error("#VALUE!");
            return !value.IsUnresolvedFormula;
        }

        // Literals and the calls that give no reference are the operands most formulas repeat.
        private static bool MayBeRange(string expression) {
            string text = expression.Trim();
            if (text.Length == 0 || text[0] is '"' or '{' or '(' || text[0] >= '0' && text[0] <= '9' && text.IndexOf(':') < 0) return false;
            return !ExcelFormulaExpressionParser.TryParseFunctionCall(text, out ExcelFormulaFunctionCallSyntax? call)
                || GetArrayFunctionName(call!.Name) is "INDEX" or "OFFSET" or "INDIRECT";
        }

        /// <summary>
        /// Finds the argument of a range function when it is an IF or CHOOSE that hands on one of its ranges whole.
        /// </summary>
        private bool TrySelectRangeBranch(string expression, out string branch) {
            branch = string.Empty;
            if (!SelectsRange(expression, 0) || !ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)) return false;
            IReadOnlyList<string> tokens = SplitFormulaArguments(call!.Arguments, preserveEmpty: true);
            int selected;
            if (GetArrayFunctionName(call.Name) == "CHOOSE") {
                if (!TryGetLookupIntegerArgument(tokens[0], out selected, out FormulaArgumentValue error) || error.IsError) return false;
            } else {
                if (!TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue operand) || operand.IsUnresolvedFormula) return false;
                FormulaArgumentValue condition = CoerceIfCondition(operand);
                if (condition.IsError) return false;
                selected = condition.Number!.Value != 0 ? 1 : 2;
            }
            if (selected < 1 || selected >= tokens.Count || tokens[selected].Length == 0) return false;
            branch = tokens[selected];
            return true;
        }

        private bool SelectsRange(string expression, int depth) {
            if (depth >= 32 || !ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)
                || GetArrayFunctionName(call!.Name) is not ("IF" or "CHOOSE")) return false;
            IReadOnlyList<string> tokens = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
            if (tokens.Count < 2 || GetArrayFunctionName(call.Name) == "IF" && tokens.Count > 3 || YieldsArray(tokens[0])) return false;
            for (int index = 1; index < tokens.Count; index++)
                if (YieldsArray(tokens[index]) || SelectsRange(tokens[index], depth + 1)) return true;
            return false;
        }
    }
}
