namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private readonly record struct FormulaArea(ExcelSheet Sheet, int Top, int Left, int Bottom, int Right) {
            internal Uri SheetKey => Sheet.FormulaSheetKey;
        }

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

        /// <summary>
        /// Resolves a reference built with the range operator between functions, as INDEX(A:A,2):INDEX(A:A,9), or with
        /// the intersection operator, when it covers one block.
        /// </summary>
        private bool TryResolveOperatorRange(string token, out ExcelSheet sheet, out int top, out int left, out int bottom, out int right) {
            sheet = this;
            top = left = bottom = right = 0;
            if (!TryResolveOperatorAreas(token, out List<FormulaArea> areas) || areas.Count != 1) return false;
            (_, top, left, bottom, right) = areas[0];
            sheet = areas[0].Sheet;
            return true;
        }

        private bool TryResolveOperatorAreas(string token, out List<FormulaArea> areas) {
            areas = new List<FormulaArea>();
            if (!HasReferenceOperator(token)) return false;
            // An operand that is no reference is tried as a value, which reads the same text as a reference again.
            var resolving = (this, _formulaEvaluationCellReference, token);
            if (!(t_resolvingOperatorAreas ??= new()).Add(resolving)) return false;
            try {
                int budget = MaxResolvedFormulaRangeCells;
                if (!TryResolveFormulaAreas(token, this, 0, areas, ref budget, out FormulaArgumentValue error)) return false;
                if (error.IsError && !_formulaReferenceError.IsError) _formulaReferenceError = error;
                return !error.IsError;
            } finally {
                t_resolvingOperatorAreas.Remove(resolving);
            }
        }

        [ThreadStatic]
        private static HashSet<(ExcelSheet Sheet, string? Cell, string Token)>? t_resolvingOperatorAreas;

        /// <summary>Reads the cells of a union, as in SUM((A1:A3,C1:C3)), or of an intersection of several blocks, area by area.</summary>
        private bool TryResolveUnionValues(string token, out List<FormulaArgumentValue> values, ref int budget,
            bool keepBlankPositions = false) {
            values = new List<FormulaArgumentValue>();
            if (!TryResolveOperatorAreas(token, out List<FormulaArea> areas)) return _formulaReferenceError.IsError && HasReferenceOperator(token);
            foreach (FormulaArea area in areas) {
                if (!TryReadFormulaRangeValues(area.Sheet, area.Top, area.Left, area.Bottom, area.Right, out var cells, ref budget)) return false;
                if (keepBlankPositions && (long)values.Count + cells.Count > MaxResolvedFormulaRangeCells) return false;
                values.AddRange(keepBlankPositions ? cells : GetAggregateValues(cells));
            }
            return true;
        }

        /// <summary>
        /// Whether an operand joins references with the range or intersection operator, or lists several in parentheses.
        /// Any other operator, literal or bracket at the top level makes it a different expression.
        /// </summary>
        private static bool HasReferenceOperator(string token) {
            int depth = 0;
            bool calls = false, range = false, qualified = false, qualifiedEnd = false, intersection = false, union = false;
            char previous = '\0';
            for (int index = 0; index < token.Length; index++) {
                char character = token[index];
                if (character == '\'' || character == '[') {
                    int close = character == '[' ? 1 : 0;
                    while (++index < token.Length) {
                        if (character == '[') {
                            if (token[index] == '\'') index++;
                            else if (token[index] == '[') close++;
                            else if (token[index] == ']' && --close == 0) break;
                        } else if (token[index] == '\'') {
                            if (index + 1 == token.Length || token[index + 1] != '\'') break;
                            index++;
                        }
                    }
                    if (index >= token.Length) return false;
                    previous = 'A';
                    continue;
                }
                if (character == '"') {
                    if (depth == 0) return false;
                    index = token.IndexOf('"', index + 1);
                    if (index < 0) return false;
                    continue;
                }
                if (character == ')') { if (--depth < 0) return false; previous = character; continue; }
                if (depth > 0) {
                    if (character == '(') depth++;
                    else if (character == ',' && depth == 1 && token[0] == '(') union = true;
                    continue;
                }
                if (char.IsWhiteSpace(character)) {
                    while (index + 1 < token.Length && char.IsWhiteSpace(token[index + 1])) index++;
                    if (index + 1 < token.Length && previous != '\0' && previous != ':' && token[index + 1] != ':') intersection = true;
                    continue;
                }
                if (character == '(') { depth++; calls = true; }
                else if (character == ':') range = true;
                else if (character == '!') { qualifiedEnd = range && qualified; qualified = true; }
                else if (!char.IsLetterOrDigit(character) && character is not ('$' or '_' or '.' or '\\')) return false;
                previous = character;
            }
            return depth == 0 && (intersection || union || range && (calls || qualifiedEnd || HasNamedEndpoint(token)));
        }

        /// <summary>Whether a name is one end of a range, as in Start:B9. Letters on both sides are columns.</summary>
        private static bool HasNamedEndpoint(string token) {
            string[] ends = token.Split(':');
            // First:Last!A1 names sheets.
            if (ends.Length != 2 || ends[1].IndexOf('!') >= 0 && ends[0].IndexOf('!') < 0) return false;
            return ends.Any(IsNamedEndpoint) && !ends.All(end => end.Length <= 4 && end.TrimStart('$').All(char.IsLetter));
        }

        private static bool IsNamedEndpoint(string end) =>
            IsFormulaDefinedNameToken(end.Trim()) && !ExcelA1.TryParseCellReferenceFast(end.Trim(), out _, out _);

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
                    out int bottom, out int right, out error, allowOperators: false)
                || scope.TryParseQualifiedFormulaWholeRange(reference, scope, out sheet, out top, out left, out bottom, out right, out _)) {
                areas.Add(new FormulaArea(sheet, top, left, bottom, right));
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
                if (TryParseFormulaErrorLiteral(definition, out string definedError)) {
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

            bool call = ExcelFormulaExpressionParser.TryParseFunctionCall(token, out ExcelFormulaFunctionCallSyntax? function);
            if (call && function!.UpperName == "OFFSET") {
                var arguments = SplitFormulaArguments(function.Arguments, preserveEmpty: true);
                if (arguments.Count is < 3 or > 5) return false;
                var source = new List<FormulaArea>(1);
                if (!TryResolveFormulaAreas(arguments[0], scope, depth + 1, source, ref budget, out error)) return false;
                if (!error.IsError && source.Count != 1) error = FormulaArgumentValue.Error("#VALUE!");
                return error.IsError;
            }
            if (call && GetArrayFunctionName(function!.Name) == "XLOOKUP") {
                IReadOnlyList<string> arguments = SplitFormulaArguments(function.Arguments, preserveEmpty: true);
                if (arguments.Count < 3
                    || !scope.TryResolveFormulaRangeReference(arguments[2], out ExcelSheet owner, out int r1, out int c1, out int r2, out int c2)
                    || !scope.TryCreateReferenceSource(owner, r1, c1, r2, c2, out FormulaLookupSource results)
                    || !scope.TrySelectXLookupSource(arguments, out FormulaLookupSource found, returnSource: results)
                    || !found.IsReference) return false;
                areas.Add(found.Area);
                return true;
            }
            if (call && GetArrayFunctionName(function!.Name) is "IF" or "CHOOSE" or "IFS" or "SWITCH")
                return scope.TrySelectBranch(function!, out string branch) && TryResolveFormulaAreas(branch, scope, depth + 1, areas, ref budget, out error);
            if (call && GetArrayFunctionName(function!.Name) is "INDIRECT" or "INDEX") return false;
            if (TryParseFormulaErrorLiteral(token, out string code)) error = FormulaArgumentValue.Error(code);
            else if (ExcelReference.TryParse(token, out ExcelReference? missing)) {
                // A link that does not store the cells leaves them unknown, not missing.
                if (missing!.Qualifier?.IndexOf('[') >= 0) return false;
                error = FormulaArgumentValue.Error("#REF!");
            }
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
                bounds = new FormulaArea(bounds.Sheet, Math.Min(bounds.Top, area.Top), Math.Min(bounds.Left, area.Left),
                    Math.Max(bounds.Bottom, area.Bottom), Math.Max(bounds.Right, area.Right));
            }
            // A link may store both ends and leave a cell between them unknown.
            if (!bounds.Sheet.CanReadCells(bounds.Top, bounds.Left, bounds.Bottom, bounds.Right)) return false;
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
                            overlap.Add(new FormulaArea(first.Sheet, top, leftColumn, bottom, rightColumn));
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
