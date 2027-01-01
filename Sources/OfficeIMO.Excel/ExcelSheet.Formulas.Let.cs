namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private FormulaLexicalScope? _formulaLexicalScope;

        private sealed class FormulaLexicalScope {
            internal readonly FormulaLexicalScope? Parent;
            internal readonly Dictionary<string, FormulaLexicalValue> Bindings = new(StringComparer.OrdinalIgnoreCase);

            internal FormulaLexicalScope(FormulaLexicalScope? parent) => Parent = parent;
        }

        private readonly struct FormulaLexicalValue {
            internal readonly FormulaArgumentValue Scalar;
            internal readonly FormulaArrayValue? Array;
            internal readonly (ExcelSheet Sheet, int Top, int Left, int Bottom, int Right)? Reference;
            internal readonly FormulaLambda? Lambda;
            internal readonly bool IsOmitted;
            /// <summary>Whether the value was made from cells of another workbook.</summary>
            internal readonly bool IsLinked;

            internal FormulaLexicalValue(FormulaArgumentValue scalar, FormulaArrayValue? array = null,
                (ExcelSheet Sheet, int Top, int Left, int Bottom, int Right)? reference = null, FormulaLambda? lambda = null,
                bool isOmitted = false, bool isLinked = false) {
                Scalar = scalar;
                Array = array;
                Reference = reference;
                Lambda = lambda;
                IsOmitted = isOmitted;
                IsLinked = isLinked;
            }

            internal FormulaLexicalValue AsLinked() => new FormulaLexicalValue(Scalar, Array, Reference, Lambda, IsOmitted, isLinked: true);

            internal static FormulaLexicalValue Omitted => new FormulaLexicalValue(FormulaArgumentValue.FromNumber(0), isOmitted: true);
        }

        private static string FormulaParameterName(string token) =>
            token.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) || token.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase) ? token.Substring(6) : token;

        // A LAMBDA declares an optional parameter as [name], which files store as _xlop.name. Elsewhere [name] is a table column.
        private static string FormulaDeclarationName(string token) =>
            token.Length > 2 && token[0] == '[' && token[token.Length - 1] == ']' ? token.Substring(1, token.Length - 2) : FormulaParameterName(token);

        private bool TryGetLexicalValue(string token, out FormulaLexicalValue value) {
            FormulaLexicalScope? scope = _formulaLexicalScope;
            if (scope != null) {
                string name = FormulaParameterName(token.Trim());
                do {
                    if (scope.Bindings.TryGetValue(name, out value)) {
                        if (value.IsLinked) NoteLinkedRead();
                        return true;
                    }
                    scope = scope.Parent;
                } while (scope != null);
            }
            value = default;
            return false;
        }

        private bool TryEvaluateLetScalar(string arguments, out FormulaArgumentValue result) {
            result = default;
            FormulaLexicalScope? previous = _formulaLexicalScope;
            try {
                return TryEnterLetScope(arguments, 0, out string calculation)
                    && (t_formulaArrayMode == FormulaArrayMode.Ordinary && TryIntersectRange(calculation, out result, out bool isRange) | isRange
                        ? !result.IsUnresolvedFormula : TryResolveFormulaArgument(calculation, out result));
            } finally {
                _formulaLexicalScope = previous;
            }
        }

        private bool TryEvaluateLetArray(string arguments, int depth, out FormulaArrayValue array,
            bool preserveScalarValue) {
            array = null!;
            FormulaLexicalScope? previous = _formulaLexicalScope;
            try {
                return TryEnterLetScope(arguments, depth, out string calculation)
                    && TryEvaluateArrayValue(calculation, depth + 1, out array, preserveScalarValue);
            } finally {
                _formulaLexicalScope = previous;
            }
        }

        private bool TryEnterLetScope(string arguments, int depth, out string calculation) {
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            calculation = string.Empty;
            if (tokens.Count < 3 || tokens.Count > 253 || (tokens.Count & 1) == 0) return false;
            _formulaLexicalScope ??= new FormulaLexicalScope(null);
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < tokens.Count - 1; index += 2) {
                string name = FormulaParameterName(tokens[index].Trim());
                if (!IsFormulaDefinedNameToken(name) || ExcelA1.TryParseCellReferenceFast(name, out _, out _)
                    || !names.Add(name) || !TryEvaluateLexicalBinding(tokens[index + 1], depth, out FormulaLexicalValue value)) return false;
                var scope = new FormulaLexicalScope(_formulaLexicalScope);
                scope.Bindings.Add(name, value);
                _formulaLexicalScope = scope;
            }
            calculation = tokens[tokens.Count - 1];
            return calculation.Length != 0;
        }

        private bool TryEvaluateLexicalBinding(string expression, int depth, out FormulaLexicalValue binding) {
            FormulaArgumentValue previous = _formulaReferenceError;
            _formulaReferenceError = default;
            int linkedReads = LinkedReads;
            try {
                if (!TryEvaluateLexicalBindingCore(expression, depth, out binding)) return false;
                if (LinkedReads != linkedReads) binding = binding.AsLinked();
                return true;
            } finally {
                _formulaReferenceError = previous;
            }
        }

        private bool TryEvaluateLexicalBindingCore(string expression, int depth, out FormulaLexicalValue binding) {
            if (TryGetLexicalValue(expression, out binding)) return true;
            if (TryGetLambdaValue(expression, out FormulaLambda lambda)) {
                binding = new FormulaLexicalValue(FormulaArgumentValue.Error("#CALC!"), lambda: lambda);
                return true;
            }
            if (expression.IndexOf('(') >= 0
                && TryGetLambdaInvocation(expression, out lambda, out string arguments))
                return TryEvaluateLambdaCall(lambda, arguments, arrayContext: true, depth, out binding);
            if (ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)
                && GetArrayFunctionName(call!.Name) is "IF" or "LET")
                return TryEvaluateLambdaResult(expression, arrayContext: true, depth, out binding);
            if (TryResolveFormulaRangeReferenceWithError(expression, out ExcelSheet sheet,
                out int top, out int left, out int bottom, out int right, out FormulaArgumentValue error)) {
                binding = new FormulaLexicalValue(default, reference: (sheet, top, left, bottom, right));
                return true;
            }
            if (error.IsError) {
                binding = new FormulaLexicalValue(error);
                return true;
            }
            if (expression.TrimStart().StartsWith("{", StringComparison.Ordinal) || IsSupportedArrayCall(expression)
                || IsConditionalArrayCall(expression) || ExcelFormulaExpressionParser.TryParseComparison(expression, out _)
                || YieldsArray(expression)) {
                if (!TryEvaluateArrayValue(expression, depth + 1, out FormulaArrayValue array, preserveScalarValue: true)) return false;
                binding = array.IsScalarArgument
                    ? new FormulaLexicalValue(array.First)
                    : new FormulaLexicalValue(array.Length == 1 ? array.First : default, array);
                return true;
            }
            if (TryResolveDefinedNameArray(expression, depth, out FormulaArrayValue named, preserveScalarValue: true)) {
                binding = named.IsScalarArgument
                    ? new FormulaLexicalValue(named.First)
                    : new FormulaLexicalValue(named.Length == 1 ? named.First : default, named);
                return true;
            }
            if (!TryResolveFormulaArgument(expression, out FormulaArgumentValue scalar) || scalar.IsUnresolvedFormula) {
                string token = expression.Trim();
                if (!IsFormulaDefinedNameToken(token) || ExcelA1.TryParseCellReferenceFast(token, out _, out _)
                    || TryGetDefinedNameReference(GetFormulaDefinedNameCatalog(), token, out _, out _, out _)) return false;
                scalar = FormulaArgumentValue.Error("#NAME?");
            }
            binding = new FormulaLexicalValue(scalar);
            return true;
        }
    }
}
