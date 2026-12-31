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
                // The calculation of a LET in an ordinary formula takes one value of a range too: SUM(LET(x,A1:A3,@x*2)).
                case "LET":
                    return FormulaArrayMode.Ordinary;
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
            if (t_formulaArrayMode == FormulaArrayMode.ArrayFormula) {
                // Which other functions calculate each selection of INDEX on its own isn't known. Those that take arrays read values.
                if (arguments.IndexOf("INDEX(", StringComparison.OrdinalIgnoreCase) < 0 || GetArgumentArrayMode(function) != FormulaArrayMode.Ordinary
                    || ExcelFormulaCapabilities.IsArrayFunction(function)) return false;
                IReadOnlyList<string> selections = SplitFormulaArguments(arguments, preserveEmpty: true);
                for (int index = 0; index < selections.Count; index++)
                    if (ReducesRange(function, index) && (selections.Count > 1 || !CalculatesEachSelection(function))
                        && ExcelFormulaExpressionParser.TryParseFunctionCall(selections[index], out ExcelFormulaFunctionCallSyntax? call)
                        && IsSelectionList(call!, out _)) return true;
                return false;
            }
            if (t_formulaArrayMode == FormulaArrayMode.ArrayArgument)
                return function is "VLOOKUP" or "HLOOKUP" && YieldsArray(SplitFormulaArguments(arguments, preserveEmpty: true)[0]);
            int first, last;
            switch (function) {
                case "MATCH": case "VLOOKUP": case "HLOOKUP": case "XMATCH":
                    first = last = 1;
                    break;
                case "XLOOKUP": case "FORECAST": case "FORECAST.LINEAR": case "FORECAST.ETS": case "FORECAST.ETS.CONFINT":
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
                case "FORECAST.ETS.SEASONALITY": case "FORECAST.ETS.STAT":
                    first = 0;
                    last = 1;
                    break;
                case "SERIESSUM":
                    first = last = 3;
                    break;
                default:
                    return false;
            }
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            bool regression = function is "LINEST" or "LOGEST" or "TREND" or "GROWTH";
            for (int index = first; index <= last && index < tokens.Count; index++)
                if (LosesArray(tokens[index], constantsKeepRanges: regression)) return true;
            return false;
        }

        /// <summary>
        /// Whether an expression gives an array in an array formula but one value in an ordinary one, or an array built
        /// from one cell of a range, as A1:A3*{1,2}, unless the function calculates every element beside a constant.
        /// </summary>
        private bool LosesArray(string expression, bool constantsKeepRanges) {
            // A cell or range reads the same in every mode.
            if (_formulaLexicalScope == null && IsPlainReferenceText(expression) && GetFormulaReferenceTextSyntax(expression) is { Split: true } reference
                && (reference.IsRange || reference.IsShape || reference.CellRow > 0)) return false;
            if (YieldsArray(expression)) return !constantsKeepRanges && IntersectsRange(expression, 0, isOperand: false);
            using var arrayFormula = new FormulaArrayModeScope(FormulaArrayMode.ArrayFormula);
            return YieldsArray(expression);
        }

        /// <summary>Whether an ordinary formula reads one cell of a range that is an operand in the expression.</summary>
        private bool IntersectsRange(string expression, int depth, bool isOperand) =>
            depth < 32 && expression.Length != 0 && GetArrayPlan(expression) is ScalarExpressionNode plan && IntersectsRange(plan, depth, isOperand);

        private bool IntersectsRange(ScalarExpressionNode node, int depth, bool isOperand) {
            if (node.Kind == ScalarExpressionNodeKind.Atom) {
                string text = node.Text!;
                if (isOperand && IsRangeOperand(text)) {
                    using var arrayFormula = new FormulaArrayModeScope(FormulaArrayMode.ArrayFormula);
                    return AtomYieldsArray(text, depth + 1, isOperand: true);
                }
                if (!ExcelFormulaExpressionParser.TryParseFunctionCall(text, out ExcelFormulaFunctionCallSyntax? call)) return false;
                string name = GetArrayFunctionName(call!.Name);
                IReadOnlyList<string> tokens = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
                for (int index = 0; index < tokens.Count; index++)
                    if (IsElementwiseArgument(name, index) && IntersectsRange(tokens[index], depth + 1, isOperand: true)) return true;
                return false;
            }
            isOperand |= node.Kind != ScalarExpressionNodeKind.Parentheses;
            if (node.Left != null && IntersectsRange(node.Left, depth, isOperand)) return true;
            if (node.Steps == null) return false;
            foreach (ScalarExpressionStep step in node.Steps)
                if (step.Right != null && IntersectsRange(step.Right, depth, isOperand)) return true;
            return false;
        }

        /// <summary>Whether an argument is a range of several cells or a calculation that an ordinary formula does with one of its cells.</summary>
        private bool ReadsRange(string expression) =>
            LosesArray(expression, constantsKeepRanges: false)
            || MayBeRange(StripReferenceParentheses(expression)) && TryResolveFormulaRangeReferenceWithError(StripReferenceParentheses(expression), out _,
                out int top, out int left, out int bottom, out int right, out _) && (top != bottom || left != right);

        // The reference syntax takes everything before the last "!" as a sheet name, so Data!A1:A3+Data!B1:B3 reads as a
        // range too. Text with an operator, a space or a quote is left to the full analysis.
        private static bool IsPlainReferenceText(string text) {
            foreach (char character in text)
                if (!char.IsLetterOrDigit(character) && character is not ('$' or ':' or '!' or '_' or '.')) return false;
            return true;
        }

        /// <summary>
        /// Whether a conditional function in the argument of a function that takes arrays has a condition calculated over
        /// ranges. SUMPRODUCT(IF(A1:A3>1,B1:B3)) needs an array formula in Excel to test every element and tests the cell
        /// beside the formula in an ordinary one, while an array constant works in any.
        /// </summary>
        private bool HasIntersectedCondition(string condition) {
            if (t_formulaArrayMode != FormulaArrayMode.ArrayArgument || !YieldsArray(condition)) return false;
            using var ordinary = new FormulaArrayModeScope(FormulaArrayMode.Ordinary);
            return !OperandYieldsArray(condition, 0);
        }

        /// <summary>
        /// Calculates a function of an ordinary formula whose value arguments are ranges from the cells beside the formula,
        /// and one whose value argument is a calculated array, as ROUND(TREND(A1:A9),2), from the array's first element.
        /// </summary>
        private bool TryEvaluateIntersectedCall(ExcelFormulaFunctionCallSyntax call, out FormulaArgumentValue result) {
            result = default;
            if (t_formulaArrayMode != FormulaArrayMode.Ordinary || _formulaEvaluationGuardState?.Suspended != null) return false;
            string function = GetArrayFunctionName(call.Name);
            IReadOnlyList<string> tokens = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
            if (!HasElementwiseArray(function, tokens)
                || !TryEvaluateElementwiseCall(call.Name, function, tokens, 0, out FormulaArrayValue array)) return false;
            result = array.First;
            return true;
        }

        /// <summary>Evaluates a formula cell that is not an array formula. A range as the whole formula gives one of its cells.</summary>
        private bool TryEvaluateOrdinaryFormula(string formula, out FormulaArgumentValue result) =>
            TryEvaluateFormulaValue(formula, out result)
            || _formulaEvaluationGuardState?.Suspended == null && (TryIntersectRange(formula.TrimStart().TrimStart('='), out result, out _)
                || TryReadFirstConstantElement(formula.TrimStart().TrimStart('='), out result));

        /// <summary>Reads the first element of an array constant such as <c>{1;2}</c>, the one an ordinary formula takes.</summary>
        private static bool TryReadFirstConstantElement(string expression, out FormulaArgumentValue value) {
            int budget = MaxFormulaArrayCells;
            bool constant = TryResolveFormulaArrayConstant(expression, ref budget, out FormulaArrayValue array);
            value = constant ? array.First : default;
            return constant;
        }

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
        /// A block of rows and columns has to cover both. <paramref name="isRange"/> is set for every range of several cells.
        /// </summary>
        private bool TryIntersectRange(string expression, out FormulaArgumentValue value, out bool isRange) {
            value = FormulaArgumentValue.UnresolvedFormula();
            isRange = false;
            // A name of LET or LAMBDA can hold an array without cells, which gives its first element.
            if (_formulaLexicalScope != null && TryGetLexicalValue(expression, out FormulaLexicalValue lexical) && lexical.Array?.Length > 1) {
                value = lexical.Array.First;
                return isRange = true;
            }
            if (expression.Length > 0 && expression[0] == '(') {
                if (expression.IndexOf(',') >= 0 && TryReduceUnion(expression, out value)) return isRange = true;
                expression = StripReferenceParentheses(expression);
            }
            if (!MayBeRange(expression) || _formulaEvaluationCellReference == null
                || !TryParseCellReference(_formulaEvaluationCellReference, out int row, out int column)) return false;
            if (!TryResolveFormulaRangeReferenceWithError(expression, out ExcelSheet sheet,
                    out int r1, out int c1, out int r2, out int c2, out FormulaArgumentValue error)) {
                // Blocks without a common cell have no value to intersect with.
                if (error.ErrorCode != "#NULL!" || !HasReferenceOperator(expression)) return false;
                value = error;
                return isRange = true;
            }
            if (r1 == r2 && c1 == c2) return false;
            isRange = true;
            if (c1 == c2) column = c1;
            else if (r1 == r2) row = r1;
            value = row >= r1 && row <= r2 && column >= c1 && column <= c2
                ? ResolveFormulaDependency(sheet, row, column) : FormulaArgumentValue.Error("#VALUE!");
            return !value.IsUnresolvedFormula;
        }

        /// <summary>Resolves an argument that takes one value, reading the cell beside the formula from a range in an ordinary formula.</summary>
        private bool TryResolveSingleValueArgument(string token, out FormulaArgumentValue value) {
            if (t_formulaArrayMode == FormulaArrayMode.Ordinary && TryIntersectRange(token, out value, out bool isRange) | isRange) {
                value = NormalizeLookupResult(value);
                return !value.IsUnresolvedFormula;
            }
            return TryResolveFormulaValueArgument(token, out value);
        }

        /// <summary>A list of several references, as in (A1,C1)+1, has no value where one belongs, only an error.</summary>
        private bool TryReduceUnion(string expression, out FormulaArgumentValue value) {
            value = FormulaArgumentValue.UnresolvedFormula();
            string text = StripReferenceParentheses(expression);
            if (SplitFormulaArguments(text).Count < 2) return false;
            var areas = new List<FormulaArea>();
            int budget = MaxResolvedFormulaRangeCells;
            if (!TryResolveFormulaAreas("(" + text + ")", this, 0, areas, ref budget, out FormulaArgumentValue error)) return false;
            value = error.IsError ? error : FormulaArgumentValue.Error("#VALUE!");
            return true;
        }

        // Literals and the calls that give no reference are the operands most formulas repeat.
        private static bool MayBeRange(string expression) {
            string text = expression.Trim();
            if (text.Length == 0 || text[0] is '"' or '{' or '(' || text[0] >= '0' && text[0] <= '9' && text.IndexOf(':') < 0) return false;
            return !ExcelFormulaExpressionParser.TryParseFunctionCall(text, out ExcelFormulaFunctionCallSyntax? call)
                || GetArrayFunctionName(call!.Name) is "INDEX" or "OFFSET" or "INDIRECT" or "ANCHORARRAY";
        }

        /// <summary>
        /// Finds the argument of a range function when it is an IF, CHOOSE, IFS or SWITCH that hands on one of its ranges whole.
        /// </summary>
        private bool TrySelectRangeBranch(string expression, out string branch) {
            branch = string.Empty;
            return SelectsRange(expression, 0) && ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)
                && TrySelectBranch(call!, out branch);
        }

        /// <summary>Finds the argument an IF, CHOOSE, IFS or SWITCH with a single condition or number hands on.</summary>
        private bool TrySelectBranch(ExcelFormulaFunctionCallSyntax call, out string branch) {
            branch = string.Empty;
            IReadOnlyList<string> tokens = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
            int selected;
            if (GetArrayFunctionName(call.Name) == "CHOOSE") {
                if (!TryGetLookupIntegerArgument(tokens[0], out selected, out FormulaArgumentValue error) || error.IsError) return false;
            } else if (GetArrayFunctionName(call.Name) is "IFS" or "SWITCH") {
                bool found = GetArrayFunctionName(call.Name) == "IFS" ? TrySelectIfsBranch(tokens, out selected, out FormulaArgumentValue error)
                    : TrySelectSwitchBranch(tokens, out selected, out error);
                if (!found || error.IsError) return false;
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
            if (depth >= 32 || !ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)) return false;
            string name = GetArrayFunctionName(call!.Name);
            if (name is not ("IF" or "CHOOSE" or "IFS" or "SWITCH")) return false;
            IReadOnlyList<string> tokens = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
            if (tokens.Count < 2 || name == "IF" && tokens.Count > 3 || YieldsArray(tokens[0])) return false;
            bool selects = false;
            for (int index = 1; index < tokens.Count; index++) {
                // IFS has a condition in front of each result. SWITCH has a value there, and can end with a default.
                bool compared = name == "IFS" ? index % 2 == 0 : name == "SWITCH" && index % 2 == 1 && index != tokens.Count - 1;
                if (!YieldsArray(tokens[index]) && (compared || !SelectsRange(tokens[index], depth + 1))) continue;
                if (compared) return false;
                selects = true;
            }
            return selects;
        }
    }
}
