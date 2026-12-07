namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateIsOmitted(string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 1 || string.IsNullOrWhiteSpace(tokens[0])) return false;

            // An error operand is supplied. Inspect its binding without leaking the
            // error into the ISOMITTED expression.
            FormulaArgumentValue previous = _formulaReferenceError;
            _formulaReferenceError = default;
            try {
                if (!TryEvaluateLambdaResult(tokens[0], arrayContext: true, 0, out FormulaLexicalValue value)) return false;
                result = FormulaArgumentValue.Boolean(value.IsOmitted);
                return true;
            } finally {
                _formulaReferenceError = previous;
            }
        }

        private bool TryEvaluateLexicalIf(string arguments, bool arrayContext, int depth, out FormulaLexicalValue value) {
            value = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count < 2 || tokens.Count > 3
                || !TryEvaluateCondition(tokens[0], out bool condition, out FormulaArgumentValue error)) return false;
            if (error.IsError) {
                value = new FormulaLexicalValue(error);
                return true;
            }
            if (!condition && tokens.Count == 2) {
                value = new FormulaLexicalValue(FormulaArgumentValue.Boolean(false));
                return true;
            }

            string selected = tokens[condition ? 1 : 2];
            if (string.IsNullOrWhiteSpace(selected)) {
                value = FormulaLexicalValue.Omitted;
                return true;
            }
            return TryEvaluateLambdaResult(selected, arrayContext, depth + 1, out value);
        }
    }
}
