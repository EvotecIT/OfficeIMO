namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private sealed class FormulaLambda {
            internal readonly ExcelSheet Sheet;
            internal readonly FormulaLexicalScope? CapturedScope;
            internal readonly string[] Parameters;
            internal readonly string Calculation;
            /// <summary>How many parameters a call has to give; the rest are declared in brackets and may be left out.</summary>
            internal readonly int RequiredParameters;
            /// <summary>A lambda calculates like the formula it is written in, and one saved as a name like an array formula.</summary>
            internal readonly FormulaArrayMode Mode;

            internal FormulaLambda(ExcelSheet sheet, FormulaLexicalScope? capturedScope, string[] parameters, string calculation,
                int? requiredParameters = null, FormulaArrayMode mode = FormulaArrayMode.ArrayFormula) {
                Mode = mode;
                RequiredParameters = requiredParameters ?? parameters.Length;
                Sheet = sheet;
                CapturedScope = capturedScope;
                Parameters = parameters;
                Calculation = calculation;
            }
        }

        private static bool IsLambdaDefinition(ExcelFormulaFunctionCallSyntax? call) =>
            call != null && (call.Name.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase)
                || call.Name.Equals("_xlfn.LAMBDA", StringComparison.OrdinalIgnoreCase));

        /// <summary>Whether the text of a defined name makes a lambda, which the name then stands for.</summary>
        internal static bool IsLambdaText(string? definition) =>
            definition != null && ExcelFormulaExpressionParser.TryParseFunctionCall(definition, out ExcelFormulaFunctionCallSyntax? call)
            && GetArrayFunctionName(call!.Name) is "LAMBDA" or "LET";

        private bool TryCreateLambda(string arguments, FormulaLexicalScope? capturedScope, out FormulaLambda lambda) {
            lambda = null!;
            var tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count == 0 || tokens.Count > 254 || string.IsNullOrWhiteSpace(tokens[tokens.Count - 1])) return false;
            var parameters = new string[tokens.Count - 1];
            int required = 0;
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < parameters.Length; index++) {
                string name = tokens[index].Trim();
                bool optional = name.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase) || name.StartsWith("[", StringComparison.Ordinal);
                if (!optional && required < index) return false;
                if (!optional) required = index + 1;
                name = FormulaDeclarationName(name);
                if (!IsFormulaDefinedNameToken(name) || name.IndexOf('.') >= 0
                    || ExcelA1.TryParseCellReferenceFast(name, out _, out _)
                    || !names.Add(name)) return false;
                parameters[index] = name;
            }
            lambda = new FormulaLambda(this, capturedScope, parameters, tokens[tokens.Count - 1], required,
                t_formulaArrayMode == FormulaArrayMode.Ordinary ? FormulaArrayMode.Ordinary : FormulaArrayMode.ArrayFormula);
            return true;
        }

        private bool TryGetLambdaValue(string expression, out FormulaLambda lambda) {
            lambda = null!;
            if (TryGetLexicalValue(expression, out FormulaLexicalValue lexical)) {
                if (lexical.Lambda == null) return false;
                lambda = lexical.Lambda;
                return true;
            }
            if (ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call))
                return IsLambdaDefinition(call) && TryCreateLambda(call!.Arguments, _formulaLexicalScope, out lambda);

            if (!TrySplitQualifiedReference(expression, out _, out string name) || !IsFormulaDefinedNameToken(name)) return false;
            FormulaDefinedNameResolutionCatalog catalog = GetFormulaDefinedNameCatalog();
            if (!TryGetDefinedNameReference(catalog, expression, out ExcelSheet sheet, out string definition, out string identity)
                || !ExcelFormulaExpressionParser.TryParseFunctionCall(definition, out call)) return false;
            using var arrayFormula = new FormulaArrayModeScope(FormulaArrayMode.ArrayFormula);
            if (IsLambdaDefinition(call)) return sheet.TryCreateLambda(call!.Arguments, null, out lambda);
            if (GetArrayFunctionName(call!.Name) != "LET") return false;
            FormulaEvaluationGuardState guard = _formulaEvaluationGuardState ??= new FormulaEvaluationGuardState();
            if (guard.ActiveDefinedNames.Count >= MaxFormulaDefinedNameExpansionDepth
                || !guard.ActiveDefinedNames.Add(identity)) return false;
            FormulaLexicalScope? prior = sheet._formulaLexicalScope;
            FormulaEvaluationGuardState? priorGuard = sheet._formulaEvaluationGuardState;
            sheet._formulaLexicalScope = null;
            sheet._formulaEvaluationGuardState = guard;
            try {
                if (!sheet.TryEvaluateLambdaResult(definition, arrayContext: true, 0, out FormulaLexicalValue value)
                    || value.Lambda == null) return false;
                lambda = value.Lambda;
                return true;
            } finally {
                guard.ActiveDefinedNames.Remove(identity);
                sheet._formulaLexicalScope = prior;
                sheet._formulaEvaluationGuardState = priorGuard;
            }
        }

        private bool TryGetLambdaInvocation(string expression, out FormulaLambda lambda, out string arguments) {
            lambda = null!;
            arguments = string.Empty;
            if (ExcelFormulaExpressionParser.TryParseLambdaInvocation(expression, out ExcelFormulaFunctionCallSyntax? definition,
                out arguments)) return TryCreateLambda(definition!.Arguments, _formulaLexicalScope, out lambda);

            expression = expression.Trim();
            if (expression.StartsWith("=", StringComparison.Ordinal)) expression = expression.Substring(1).TrimStart();
            string callable = expression;
            string qualifier = string.Empty;
            int sheetEnd = FindLambdaCallSheetSeparator(expression);
            if (sheetEnd > 0) {
                qualifier = expression.Substring(0, sheetEnd + 1);
                callable = expression.Substring(sheetEnd + 1);
            }
            int opening = callable.IndexOf('(');
            if (opening < 0) return false;
            if (ExcelFormulaExpressionParser.TryParseReturnedLambdaCalls(callable, out string first, out List<string> calls)) {
                arguments = calls[calls.Count - 1];
                return TryGetReturnedLambda(qualifier + first, calls, out lambda);
            }
            if (!ExcelFormulaExpressionParser.TryParseFunctionCall(callable, out ExcelFormulaFunctionCallSyntax? call)
                || call!.IsBuiltIn || IsLambdaDefinition(call)
                || !TryGetLambdaValue(qualifier + call.Name, out lambda)) return false;
            arguments = call.Arguments;
            return true;
        }

        /// <summary>Evaluates all calls but the last one, each of which has to return the lambda that the next one calls.</summary>
        private bool TryGetReturnedLambda(string first, List<string> calls, out FormulaLambda lambda) {
            lambda = null!;
            FormulaEvaluationGuardState guard = BeginLambdaArguments();
            try {
                if (!TryEvaluateLambdaResult(first, arrayContext: true, 0, out FormulaLexicalValue value)) return false;
                for (int index = 0; index < calls.Count - 1; index++) {
                    if (value.Lambda == null || !TryEvaluateLambdaCall(value.Lambda, calls[index], arrayContext: true, 0, out value)) return false;
                }
                if (value.Lambda == null) return false;
                lambda = value.Lambda;
                return true;
            } finally {
                guard.LambdaArgumentsDepth--;
            }
        }

        private static int FindLambdaCallSheetSeparator(string expression) {
            bool quoted = false;
            for (int index = 0; index < expression.Length; index++) {
                char character = expression[index];
                if (character == '\'') {
                    if (quoted && index + 1 < expression.Length && expression[index + 1] == '\'') index++;
                    else quoted = !quoted;
                } else if (!quoted && character == '!') {
                    return index;
                } else if (!quoted && character == '(') {
                    break;
                }
            }
            return -1;
        }

        private FormulaEvaluationGuardState BeginLambdaArguments() {
            FormulaEvaluationGuardState guard = _formulaEvaluationGuardState ??= new FormulaEvaluationGuardState();
            if (guard.LambdaArgumentsDepth++ == 0) guard.RemainingLambdaInvocations = MaxFormulaArrayCells;
            return guard;
        }

        private bool TryEvaluateLambdaCall(FormulaLambda lambda, string arguments, bool arrayContext, int depth,
            out FormulaLexicalValue value) {
            FormulaEvaluationGuardState guard = BeginLambdaArguments();
            try { return TryEvaluateLambdaCallCore(lambda, arguments, arrayContext, depth, out value); }
            finally { guard.LambdaArgumentsDepth--; }
        }

        private bool TryEvaluateLambdaCallCore(FormulaLambda lambda, string arguments, bool arrayContext, int depth,
            out FormulaLexicalValue value) {
            value = default;
            IReadOnlyList<string> tokens = string.IsNullOrWhiteSpace(arguments)
                ? Array.Empty<string>() : SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count < lambda.RequiredParameters || tokens.Count > lambda.Parameters.Length) {
                value = new FormulaLexicalValue(FormulaArgumentValue.Error("#VALUE!"));
                return true;
            }
            var inputs = new FormulaLexicalValue[tokens.Count];
            for (int index = 0; index < tokens.Count; index++) {
                if (string.IsNullOrWhiteSpace(tokens[index])) inputs[index] = FormulaLexicalValue.Omitted;
                else if (!TryEvaluateLexicalBinding(tokens[index], depth, out inputs[index])) return false;
            }
            return TryInvokeLambda(lambda, inputs, arrayContext, out value, lambda.Mode);
        }

        /// <remarks>A call in the formula keeps the mode of the lambda. MAP, BYROW, GROUPBY and the like hand over whole rows and arrays.</remarks>
        private bool TryInvokeLambda(FormulaLambda lambda, IReadOnlyList<FormulaLexicalValue> inputs, bool arrayContext,
            out FormulaLexicalValue value, FormulaArrayMode mode = FormulaArrayMode.ArrayFormula) {
            value = default;
            FormulaEvaluationGuardState guard = _formulaEvaluationGuardState ??= new FormulaEvaluationGuardState();
            if (guard.RemainingLambdaInvocations-- <= 0) return false;
            if (guard.LambdaDepth >= MaxFormulaDefinedNameExpansionDepth || !HasSufficientFormulaExecutionStack()) {
                value = new FormulaLexicalValue(FormulaArgumentValue.Error("#NUM!"));
                return true;
            }
            ExcelSheet sheet = lambda.Sheet;
            FormulaLexicalScope? prior = sheet._formulaLexicalScope;
            int priorDepth = sheet._scalarFormulaEvaluationDepth;
            FormulaEvaluationGuardState? priorGuard = sheet._formulaEvaluationGuardState;
            var scope = new FormulaLexicalScope(lambda.CapturedScope);
            for (int index = 0; index < lambda.Parameters.Length; index++)
                scope.Bindings.Add(lambda.Parameters[index], index < inputs.Count ? inputs[index] : FormulaLexicalValue.Omitted);
            sheet._formulaLexicalScope = scope;
            sheet._scalarFormulaEvaluationDepth = 0;
            sheet._formulaEvaluationGuardState = guard;
            guard.LambdaDepth++;
            using var arrayFormula = new FormulaArrayModeScope(mode);
            try {
                return sheet.TryEvaluateLambdaResult(lambda.Calculation, arrayContext, 0, out value);
            } finally {
                guard.LambdaDepth--;
                sheet._formulaLexicalScope = prior;
                sheet._scalarFormulaEvaluationDepth = priorDepth;
                sheet._formulaEvaluationGuardState = priorGuard;
            }
        }

        private bool TryEvaluateLambdaResult(string expression, bool arrayContext, int depth, out FormulaLexicalValue value) {
            value = default;
            if (depth >= 32 || !HasSufficientFormulaExecutionStack()) return false;
            if (TryGetLexicalValue(expression, out FormulaLexicalValue binding) && binding.IsOmitted) {
                value = binding;
                return true;
            }
            if (TryGetLambdaValue(expression, out FormulaLambda returned)) {
                value = new FormulaLexicalValue(FormulaArgumentValue.Error("#CALC!"), lambda: returned);
                return true;
            }
            if (expression.IndexOf('(') >= 0
                && TryGetLambdaInvocation(expression, out FormulaLambda nested, out string nestedArguments))
                return TryEvaluateLambdaCall(nested, nestedArguments, arrayContext, depth, out value);
            if (ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)) {
                string function = GetArrayFunctionName(call!.Name);
                if (function == "IF") return TryEvaluateLexicalIf(call.Arguments, arrayContext, depth, out value);
                if (function == "LET") {
                    FormulaLexicalScope? prior = _formulaLexicalScope;
                    try {
                        return TryEnterLetScope(call.Arguments, depth, out string calculation)
                            && TryEvaluateLambdaResult(calculation, arrayContext, depth + 1, out value);
                    } finally {
                        _formulaLexicalScope = prior;
                    }
                }
            }
            if (arrayContext) {
                if (!TryEvaluateArrayValue(expression, depth, out FormulaArrayValue array, preserveScalarValue: true)) return false;
                value = array.IsScalarArgument
                    ? new FormulaLexicalValue(array.First)
                    : new FormulaLexicalValue(array.Length == 1 ? array.First : default, array);
                return true;
            }
            if (!TryResolveFormulaArgument(expression, out FormulaArgumentValue scalar) || scalar.IsUnresolvedFormula) return false;
            value = new FormulaLexicalValue(scalar);
            return true;
        }

        private bool TryEvaluateLambdaArrayResult(FormulaLambda lambda, string arguments, int depth, out FormulaArrayValue array) {
            array = null!;
            if (!TryEvaluateLambdaCall(lambda, arguments, arrayContext: true, depth, out FormulaLexicalValue value)) return false;
            array = value.Array ?? new FormulaArrayValue(1, 1, new[] { value.Scalar }, isScalarArgument: true);
            return true;
        }
    }
}
