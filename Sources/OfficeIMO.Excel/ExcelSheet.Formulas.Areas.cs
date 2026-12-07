namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private readonly record struct FormulaArea(Uri SheetKey, int Top, int Left, int Bottom, int Right);

        private bool TryEvaluateAreas(string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 1) return false;
            var areas = new List<FormulaArea>();
            int budget = MaxResolvedFormulaRangeCells;
            if (!TryResolveFormulaAreas(tokens[0], this, 0, areas, ref budget, out result)
                || HasReadUnevaluatedReferenceMetadataOperand()) return false;
            if (!result.IsError) result = FormulaArgumentValue.FromNumber(areas.Count);
            return true;
        }

        private bool TryResolveFormulaAreas(string expression, ExcelSheet scope, int depth, List<FormulaArea> areas,
            ref int budget, out FormulaArgumentValue error) {
            error = default;
            if (budget-- <= 0 || depth >= MaxFormulaDefinedNameExpansionDepth || expression.Length > MaxSupportedFormulaLength
                || !HasSufficientFormulaExecutionStack()) return false;
            string token = expression.Trim().TrimStart('=').Trim();
            if (token.Length >= 2 && token[0] == '('
                && ExcelFormulaExpressionParser.TryParseFunctionCall("AREAS" + token, out ExcelFormulaFunctionCallSyntax? group)) {
                foreach (string part in SplitFormulaArguments(group!.Arguments, preserveEmpty: true)) {
                    if (!TryResolveFormulaAreas(part, scope, depth + 1, areas, ref budget, out error)) return false;
                    if (error.IsError) return true;
                }
                return true;
            }

            IReadOnlyList<ExcelFormulaSyntaxNode> syntax = ExcelFormulaSyntaxTree.Parse(token).Nodes;
            IReadOnlyList<string>? intersection = SplitAreaOperator(token, syntax, intersection: true);
            if (intersection != null)
                return TryIntersectFormulaAreas(intersection, scope, depth, areas, ref budget, out error);

            _ = scope.TryGetFormulaSheetSpan(token, out _, out bool sheetSpan);
            if (sheetSpan) {
                error = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            string reference = syntax.Count == 1 && syntax[0] is ExcelFormulaReferenceSyntax direct ? direct.Reference.ToString()
                : token.EndsWith("[]", StringComparison.Ordinal) ? token.Substring(0, token.Length - 2) : token;
            if (scope.TryResolveFormulaRangeReferenceWithError(reference, out ExcelSheet sheet, out int top, out int left,
                    out int bottom, out int right, out error)
                || scope.TryParseQualifiedFormulaWholeRange(reference, scope, out sheet, out top, out left, out bottom, out right, out _)) {
                areas.Add(new FormulaArea(sheet.FormulaSheetKey, top, left, bottom, right));
                return true;
            }
            if (error.IsError) return true;

            IReadOnlyList<string>? endpoints = SplitAreaOperator(token, syntax, intersection: false);
            if (endpoints != null) return TryResolveFormulaAreaSpan(endpoints, scope, depth, areas, ref budget, out error);

            var names = GetFormulaDefinedNameCatalog();
            if (TrySplitQualifiedReference(token, out _, out string name) && IsFormulaDefinedNameToken(name)
                && scope.TryGetDefinedNameReference(names, token, out ExcelSheet defaultSheet,
                    out string definition, out string identity, allowReferenceUnion: true)) {
                if (definition.Length > MaxSupportedFormulaLength) return false;
                if (TryParseDefinedNameError(definition, names, out string definedError)) {
                    error = FormulaArgumentValue.Error(definedError);
                    return true;
                }
                var active = (_formulaEvaluationGuardState ??= new FormulaEvaluationGuardState()).ActiveDefinedNames;
                if (!active.Add(identity)) return false;
                try {
                    foreach (string part in SplitFormulaArguments(definition, preserveEmpty: true)) {
                        if (!TryResolveFormulaAreas(part, defaultSheet, depth + 1, areas, ref budget, out error)) return false;
                        if (error.IsError) return true;
                    }
                    return true;
                } finally {
                    active.Remove(identity);
                }
            }

            bool call = ExcelFormulaExpressionParser.TryParseSupportedFunctionCall(token, out ExcelFormulaFunctionCallSyntax? function);
            if (call && function!.UpperName == "OFFSET") {
                var arguments = SplitFormulaArguments(function.Arguments, preserveEmpty: true);
                if (arguments.Count is < 3 or > 5) return false;
                var source = new List<FormulaArea>(1);
                if (!TryResolveFormulaAreas(arguments[0], scope, depth + 1, source, ref budget, out error)) return false;
                if (!error.IsError && source.Count != 1) error = FormulaArgumentValue.Error("#VALUE!");
                return error.IsError;
            }
            if (call && function!.UpperName is "INDIRECT" or "INDEX") return false;
            if (TryParseFormulaErrorLiteral(token, out string code)) error = FormulaArgumentValue.Error(code);
            else if (ExcelReference.TryParse(token, out _)) error = FormulaArgumentValue.Error("#REF!");
            else if (scope.TryResolveFormulaArgument(token, out FormulaArgumentValue value) && !value.IsUnresolvedFormula)
                error = value.IsError ? value : FormulaArgumentValue.Error("#VALUE!");
            else if (TryParseStructuredTableReference(token, out _, out _))
                error = FormulaArgumentValue.Error("#VALUE!");
            else return false;
            return true;
        }

        private bool TryResolveFormulaAreaSpan(IReadOnlyList<string> operands, ExcelSheet scope, int depth,
            List<FormulaArea> areas, ref int budget, out FormulaArgumentValue error) {
            error = default;
            if (operands.Count != 2) return false;
            var first = new List<FormulaArea>(1);
            if (!TryResolveFormulaAreas(operands[0], scope, depth + 1, first, ref budget, out error)) return false;
            if (error.IsError) return true;
            var second = new List<FormulaArea>(1);
            if (!TryResolveFormulaAreas(operands[1], scope, depth + 1, second, ref budget, out error)) return false;
            if (error.IsError) return true;
            if (first.Count == 0 || second.Count == 0) return false;
            FormulaArea bounds = first[0];
            // The range operator encloses both references, including all areas of a union endpoint.
            foreach (FormulaArea area in first.Concat(second)) {
                if (area.SheetKey != bounds.SheetKey) {
                    error = FormulaArgumentValue.Error("#VALUE!");
                    return true;
                }
                bounds = new FormulaArea(bounds.SheetKey, Math.Min(bounds.Top, area.Top), Math.Min(bounds.Left, area.Left),
                    Math.Max(bounds.Bottom, area.Bottom), Math.Max(bounds.Right, area.Right));
            }
            areas.Add(bounds);
            return true;
        }

        private bool TryIntersectFormulaAreas(IReadOnlyList<string> operands, ExcelSheet scope, int depth,
            List<FormulaArea> areas, ref int budget, out FormulaArgumentValue error) {
            var left = new List<FormulaArea>();
            if (!TryResolveFormulaAreas(operands[0], scope, depth + 1, left, ref budget, out error)) return false;
            if (error.IsError) return true;
            for (int i = 1; i < operands.Count; i++) {
                var right = new List<FormulaArea>();
                if (!TryResolveFormulaAreas(operands[i], scope, depth + 1, right, ref budget, out error)) return false;
                if (error.IsError) return true;
                if ((long)left.Count * right.Count > budget) return false;
                budget -= left.Count * right.Count;
                var overlap = new List<FormulaArea>();
                foreach (FormulaArea first in left) {
                    foreach (FormulaArea second in right) {
                        if (first.SheetKey != second.SheetKey) continue;
                        int top = Math.Max(first.Top, second.Top), leftColumn = Math.Max(first.Left, second.Left);
                        int bottom = Math.Min(first.Bottom, second.Bottom), rightColumn = Math.Min(first.Right, second.Right);
                        if (top <= bottom && leftColumn <= rightColumn)
                            overlap.Add(new FormulaArea(first.SheetKey, top, leftColumn, bottom, rightColumn));
                    }
                }
                left = overlap;
            }
            if (left.Count == 0) error = FormulaArgumentValue.Error("#NULL!");
            else areas.AddRange(left);
            return true;
        }

        private static IReadOnlyList<string>? SplitAreaOperator(string expression, IReadOnlyList<ExcelFormulaSyntaxNode> nodes, bool intersection) {
            List<string>? operands = null;
            int depth = 0, offset = 0, start = 0;
            foreach (ExcelFormulaSyntaxNode syntax in nodes) {
                // References, qualified names and literals are atomic, even when they contain spaces.
                if (syntax is ExcelFormulaTextSyntax) {
                    for (int i = 0; i < syntax.Text.Length; i++) {
                        char character = syntax.Text[i];
                        if (character is '(' or '{' or '[') depth++;
                        else if (character is ')' or '}' or ']') depth--;
                        else if (depth == 0 && (intersection ? char.IsWhiteSpace(character) : character == ':')) {
                            int position = offset + i;
                            if (intersection && IsAreaColonSpacing(expression, position)) continue;
                            if (position > start) (operands ??= new List<string>()).Add(expression.Substring(start, position - start));
                            start = position + 1;
                        }
                    }
                }
                offset += syntax.Text.Length;
            }
            if (operands == null || start >= expression.Length) return null;
            operands.Add(expression.Substring(start));
            return operands;
        }

        private static bool IsAreaColonSpacing(string expression, int position) {
            int before = position - 1, after = position + 1;
            while (before >= 0 && char.IsWhiteSpace(expression[before])) before--;
            while (after < expression.Length && char.IsWhiteSpace(expression[after])) after++;
            return before >= 0 && expression[before] == ':' || after < expression.Length && expression[after] == ':';
        }

        private bool HasReadUnevaluatedReferenceMetadataOperand() =>
            _formulaEvaluationDepthFrames is { Count: > 0 } frames && frames.Peek().UsedUnevaluatedFormulaCache;
    }
}
