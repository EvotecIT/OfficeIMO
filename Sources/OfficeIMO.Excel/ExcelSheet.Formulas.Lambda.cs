namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private sealed class FormulaLambda {
            internal readonly ExcelSheet Sheet;
            internal readonly FormulaLexicalScope? CapturedScope;
            internal readonly string[] Parameters;
            internal readonly string Calculation;

            internal FormulaLambda(ExcelSheet sheet, FormulaLexicalScope? capturedScope, string[] parameters, string calculation) {
                Sheet = sheet;
                CapturedScope = capturedScope;
                Parameters = parameters;
                Calculation = calculation;
            }
        }

        private static bool IsLambdaDefinition(ExcelFormulaFunctionCallSyntax? call) =>
            call != null && (call.Name.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase)
                || call.Name.Equals("_xlfn.LAMBDA", StringComparison.OrdinalIgnoreCase));

        private bool TryCreateLambda(string arguments, FormulaLexicalScope? capturedScope, out FormulaLambda lambda) {
            lambda = null!;
            var tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count == 0 || tokens.Count > 254 || string.IsNullOrWhiteSpace(tokens[tokens.Count - 1])) return false;
            var parameters = new string[tokens.Count - 1];
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < parameters.Length; index++) {
                string name = FormulaParameterName(tokens[index].Trim());
                if (!IsFormulaDefinedNameToken(name) || name.IndexOf('.') >= 0
                    || ExcelA1.TryParseCellReferenceFast(name, out _, out _)
                    || name.Equals("R", StringComparison.OrdinalIgnoreCase)
                    || name.Equals("C", StringComparison.OrdinalIgnoreCase)
                    || !names.Add(name)) return false;
                parameters[index] = name;
            }
            lambda = new FormulaLambda(this, capturedScope, parameters, tokens[tokens.Count - 1]);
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
            if (!TryGetDefinedNameReference(catalog, expression, out ExcelSheet sheet, out string definition, out _)) return false;
            return ExcelFormulaExpressionParser.TryParseFunctionCall(definition, out call) && IsLambdaDefinition(call)
                && sheet.TryCreateLambda(call!.Arguments, null, out lambda);
        }

        private bool TryGetLambdaInvocation(string expression, out FormulaLambda lambda, out string arguments) {
            lambda = null!;
            arguments = string.Empty;
            if (ExcelFormulaExpressionParser.TryParseLambdaInvocation(expression, out ExcelFormulaFunctionCallSyntax? definition,
                out arguments)) return TryCreateLambda(definition!.Arguments, _formulaLexicalScope, out lambda);

            string callable = expression;
            string qualifier = string.Empty;
            int opening = expression.IndexOf('(');
            if (opening < 0) return false;
            int sheetEnd = expression.LastIndexOf('!', opening);
            if (sheetEnd > 0) {
                qualifier = expression.Substring(0, sheetEnd + 1);
                callable = expression.Substring(sheetEnd + 1);
            }
            if (!ExcelFormulaExpressionParser.TryParseFunctionCall(callable, out ExcelFormulaFunctionCallSyntax? call)
                || call!.IsBuiltIn || IsLambdaDefinition(call)
                || !TryGetLambdaValue(qualifier + call.Name, out lambda)) return false;
            arguments = call.Arguments;
            return true;
        }

        private bool TryEvaluateLambdaCall(FormulaLambda lambda, string arguments, bool arrayContext, int depth,
            out FormulaLexicalValue value) {
            value = default;
            IReadOnlyList<string> tokens = string.IsNullOrWhiteSpace(arguments)
                ? Array.Empty<string>() : SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != lambda.Parameters.Length) {
                value = new FormulaLexicalValue(FormulaArgumentValue.Error("#VALUE!"));
                return true;
            }
            var inputs = new FormulaLexicalValue[tokens.Count];
            for (int index = 0; index < tokens.Count; index++) {
                if (string.IsNullOrWhiteSpace(tokens[index])) continue;
                if (!TryEvaluateLexicalBinding(tokens[index], depth, out inputs[index])) return false;
            }
            return TryInvokeLambda(lambda, inputs, arrayContext, out value);
        }

        private bool TryInvokeLambda(FormulaLambda lambda, IReadOnlyList<FormulaLexicalValue> inputs, bool arrayContext,
            out FormulaLexicalValue value) {
            value = default;
            FormulaEvaluationGuardState guard = _formulaEvaluationGuardState ??= new FormulaEvaluationGuardState();
            if (guard.LambdaDepth >= MaxFormulaDefinedNameExpansionDepth || !HasSufficientFormulaExecutionStack()) {
                value = new FormulaLexicalValue(FormulaArgumentValue.Error("#NUM!"));
                return true;
            }
            ExcelSheet sheet = lambda.Sheet;
            FormulaLexicalScope? prior = sheet._formulaLexicalScope;
            int priorDepth = sheet._scalarFormulaEvaluationDepth;
            var scope = new FormulaLexicalScope(lambda.CapturedScope);
            for (int index = 0; index < lambda.Parameters.Length; index++) scope.Bindings.Add(lambda.Parameters[index], inputs[index]);
            sheet._formulaLexicalScope = scope;
            sheet._scalarFormulaEvaluationDepth = 0;
            guard.LambdaDepth++;
            try {
                if (arrayContext) {
                    if (!sheet.TryEvaluateArrayValue(lambda.Calculation, 0, out FormulaArrayValue array,
                        preserveScalarValue: true)) return false;
                    value = new FormulaLexicalValue(array.Values.Length == 1 ? array.Values[0] : default, array);
                    return true;
                }
                if (!sheet.TryResolveFormulaArgument(lambda.Calculation, out FormulaArgumentValue scalar)
                    || scalar.IsUnresolvedFormula) return false;
                value = new FormulaLexicalValue(scalar);
                return true;
            } finally {
                guard.LambdaDepth--;
                sheet._formulaLexicalScope = prior;
                sheet._scalarFormulaEvaluationDepth = priorDepth;
            }
        }
    }
}
