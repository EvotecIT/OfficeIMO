using System.Globalization;

namespace OfficeIMO.Excel {
    internal sealed class ExcelFormulaFunctionCallSyntax {
        internal ExcelFormulaFunctionCallSyntax(string name, string arguments, int nameStart, int nameLength) {
            Name = name;
            Arguments = arguments;
            NameStart = nameStart;
            NameLength = nameLength;
            UpperName = ExcelFormulaCapabilities.ToCanonicalFunctionName(name, out bool builtIn, out bool textFunction);
            IsBuiltIn = builtIn;
            IsTextFunction = textFunction;
            IsLegacyStatistic = UpperName is "STDEV" or "STDEVP" or "VAR" or "VARP" or "PERCENTILE"
                or "QUARTILE" or "PERCENTRANK" or "RANK" or "FORECAST" or "PERCENTILE.INC" or "PERCENTILE.EXC"
                or "QUARTILE.INC" or "QUARTILE.EXC" or "PERCENTRANK.INC" or "PERCENTRANK.EXC" or "RANK.EQ" or "RANK.AVG"
                or "FORECAST.LINEAR";
            IsStoredByOwnName = name[0] != '_';
            CanReturnReference = name.Equals("OFFSET", StringComparison.OrdinalIgnoreCase)
                || name.Equals("INDIRECT", StringComparison.OrdinalIgnoreCase) || name.Equals("INDEX", StringComparison.OrdinalIgnoreCase);
        }

        internal string Name { get; }
        /// <summary>The upper-case name, resolved once; built-in names share one string instance each.</summary>
        internal string UpperName { get; }
        internal bool IsLegacyStatistic { get; }
        internal bool IsBuiltIn { get; }
        internal bool IsTextFunction { get; }
        /// <summary>Whether the name has no storage prefix such as <c>_xlfn.</c>, so the text needs no rewriting.</summary>
        internal bool IsStoredByOwnName { get; }
        /// <summary>Whether the call can select a cell or range: OFFSET, INDIRECT or INDEX.</summary>
        internal bool CanReturnReference { get; }
        /// <summary>
        /// Set once an evaluation found that no typed function handles this call, only the numeric core. The routing depends
        /// on the name and arguments alone, so later evaluations of the same text go straight there.
        /// </summary>
        internal bool IsNumericCoreCall { get; set; }
        /// <summary>The array mode the function gives its arguments, kept by the evaluator; zero until it is looked up.</summary>
        internal byte ArgumentArrayMode { get; set; }
        internal string Arguments { get; }
        internal int NameStart { get; }
        internal int NameLength { get; }
    }

    internal sealed class ExcelFormulaBinaryExpressionSyntax {
        internal ExcelFormulaBinaryExpressionSyntax(string left, string @operator, string right) {
            Left = left;
            Operator = @operator;
            Right = right;
        }

        internal string Left { get; }
        internal string Operator { get; }
        internal string Right { get; }
    }

    /// <summary>
    /// Bounded lexical parser for the lightweight evaluator's top-level expression shapes.
    /// It deliberately does not claim to be a complete Excel calculation grammar; unsupported
    /// shapes fail closed and are left for Excel to calculate.
    /// </summary>
    internal static class ExcelFormulaExpressionParser {
        internal static bool TryParseTextLiteral(string token, out string text) {
            text = string.Empty;
            if (token.Length < 2 || token[0] != '"' || token[token.Length - 1] != '"') return false;
            for (int index = 1; index < token.Length - 1; index++) {
                if (token[index] != '"') continue;
                if (index + 1 >= token.Length - 1 || token[index + 1] != '"') return false;
                index++;
            }
            text = token.Substring(1, token.Length - 2).Replace("\"\"", "\"");
            return true;
        }

        [ThreadStatic]
        private static string? _lastSupportedCallText;
        [ThreadStatic]
        private static ExcelFormulaFunctionCallSyntax? _lastSupportedCall;

        /// <summary>
        /// Parses a built-in function call. Inside a calculation pass every parse comes from the workbook's
        /// <see cref="ExcelFormulaSyntaxCache"/>. Outside one, the evaluator asks this twice for each call it evaluates,
        /// once to classify an operand and once to evaluate it, with the same text instance, so the last answer is
        /// kept per thread. The text alone determines the answer, so an edited formula, being new text, is parsed afresh.
        /// </summary>
        internal static bool TryParseSupportedFunctionCall(string formula, out ExcelFormulaFunctionCallSyntax? call) {
            if (formula != null && ExcelFormulaSyntaxCache.Current != null) {
                call = TryParseFunctionCall(formula, out ExcelFormulaFunctionCallSyntax? cached) && cached!.IsBuiltIn ? cached : null;
                return call != null;
            }
            if (formula != null && ReferenceEquals(formula, _lastSupportedCallText)) {
                call = _lastSupportedCall;
                return call != null;
            }
            call = TryParseFunctionCall(formula!, out ExcelFormulaFunctionCallSyntax? parsed)
                && parsed!.IsBuiltIn
                    ? parsed
                    : null;
            _lastSupportedCallText = formula;
            _lastSupportedCall = call;
            return call != null;
        }

        internal static bool TryParseFunctionCall(string formula, out ExcelFormulaFunctionCallSyntax? call) {
            ExcelFormulaSyntaxCache? cache = formula == null ? null : ExcelFormulaSyntaxCache.Current;
            if (cache == null) return TryParseFunctionCallCore(formula!, out call);
            ExcelFormulaSyntaxCache.Entry entry = cache.Get(formula!);
            if (!entry.HasCall) {
                TryParseFunctionCallCore(formula!, out entry.Call);
                entry.HasCall = true;
            }
            call = entry.Call;
            return call != null;
        }

        private static bool TryParseFunctionCallCore(string formula, out ExcelFormulaFunctionCallSyntax? call) =>
            TryParseFunctionCallCore(formula, out call, allowTrailing: false, out _);

        internal static bool TryParseLambdaInvocation(string formula, out ExcelFormulaFunctionCallSyntax? definition,
            out string arguments) {
            arguments = string.Empty;
            definition = null;
            if (formula.IndexOf("LAMBDA", StringComparison.OrdinalIgnoreCase) < 0
                || !TryParseFunctionCallCore(formula, out definition, allowTrailing: true, out int end)
                || end == formula.Length || formula[end] != '('
                || !definition!.Name.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase)
                    && !definition.Name.Equals("_xlfn.LAMBDA", StringComparison.OrdinalIgnoreCase)
                || !TryReadCallArguments(formula, ref end, out int argumentsStart, out int argumentsLength)) return false;
            SkipWhitespace(formula, ref end);
            if (end != formula.Length) return false;
            arguments = formula.Substring(argumentsStart, argumentsLength);
            return true;
        }

        /// <summary>Splits calls of a returned lambda, as in Adder(1)(2), into the first call and the arguments of those after it.</summary>
        internal static bool TryParseReturnedLambdaCalls(string formula, out string first, out List<string> calls) {
            first = string.Empty;
            calls = new List<string>();
            // After a space, the parenthesis is an intersection.
            if (formula.IndexOf(")(", StringComparison.Ordinal) < 0
                || !TryParseFunctionCallCore(formula, out _, allowTrailing: true, out int end) || formula[end - 1] != ')') return false;
            first = formula.Substring(0, end);
            while (end < formula.Length && formula[end] == '(') {
                if (!TryReadCallArguments(formula, ref end, out int start, out int length)) return false;
                calls.Add(formula.Substring(start, length));
            }
            SkipWhitespace(formula, ref end);
            return calls.Count > 0 && end == formula.Length;
        }

        private static bool TryParseFunctionCallCore(string formula, out ExcelFormulaFunctionCallSyntax? call,
            bool allowTrailing, out int end) {
            call = null;
            end = 0;
            if (formula == null) return false;
            int cursor = 0;
            SkipWhitespace(formula, ref cursor);
            if (cursor < formula.Length && formula[cursor] == '=') {
                cursor++;
                SkipWhitespace(formula, ref cursor);
            }
            int nameStart = cursor;
            if (cursor >= formula.Length || !IsNameStart(formula[cursor])) return false;
            cursor++;
            while (cursor < formula.Length && IsNamePart(formula[cursor])) cursor++;
            int nameEnd = cursor;
            SkipWhitespace(formula, ref cursor);
            if (cursor >= formula.Length || formula[cursor] != '(') return false;

            if (!TryReadCallArguments(formula, ref cursor, out int argumentsStart, out int argumentsLength)) return false;
            SkipWhitespace(formula, ref cursor);
            if (!allowTrailing && cursor != formula.Length) return false;
            end = cursor;

            call = new ExcelFormulaFunctionCallSyntax(
                formula.Substring(nameStart, nameEnd - nameStart),
                formula.Substring(argumentsStart, argumentsLength),
                nameStart,
                nameEnd - nameStart);
            return true;
        }

        /// <summary>Removes the parentheses around a whole expression, however many there are, in one pass over the text.</summary>
        internal static string StripEnclosingParentheses(string expression) {
            string text = expression.Trim();
            int leading = 0, cursor = 0;
            for (; cursor < text.Length && (text[cursor] == '(' || char.IsWhiteSpace(text[cursor])); cursor++)
                if (text[cursor] == '(') leading++;
            if (leading == 0) return text;

            var closings = new int[leading];
            cursor = 0;
            if (!TryReadCallArguments(text, ref cursor, out _, out _, closings)) return text;
            int start = 0, end = text.Length;
            foreach (int closing in closings) {
                if (end - start <= 2 || closing != end - 1) break;
                start++;
                end--;
                while (start < end && char.IsWhiteSpace(text[start])) start++;
                while (end > start && char.IsWhiteSpace(text[end - 1])) end--;
            }
            return text.Substring(start, end - start);
        }

        // closings receives the positions that end the parentheses the text starts with, the outermost first.
        private static bool TryReadCallArguments(string formula, ref int cursor, out int argumentsStart, out int argumentsLength,
            int[]? closings = null) {
            argumentsLength = 0;
            argumentsStart = ++cursor;
            int depth = 1;
            int structuredDepth = 0;
            bool inString = false;
            bool inQuotedQualifier = false;
            while (cursor < formula.Length) {
                char current = formula[cursor];
                if (inString) {
                    if (current == '"') {
                        if (cursor + 1 < formula.Length && formula[cursor + 1] == '"') {
                            cursor += 2;
                            continue;
                        }
                        inString = false;
                    }
                    cursor++;
                    continue;
                }
                if (inQuotedQualifier) {
                    if (current == '\'') {
                        if (cursor + 1 < formula.Length && formula[cursor + 1] == '\'') {
                            cursor += 2;
                            continue;
                        }
                        inQuotedQualifier = false;
                    }
                    cursor++;
                    continue;
                }
                if (current == '"') { inString = true; cursor++; continue; }
                if (structuredDepth > 0 && current == '\'') {
                    cursor += cursor + 1 < formula.Length ? 2 : 1;
                    continue;
                }
                if (current == '\'') { inQuotedQualifier = true; cursor++; continue; }
                if (current == '[') { structuredDepth++; cursor++; continue; }
                if (current == ']' && structuredDepth > 0) { structuredDepth--; cursor++; continue; }
                if (structuredDepth == 0 && current == '(') { depth++; cursor++; continue; }
                if (structuredDepth == 0 && current == ')') {
                    depth--;
                    if (closings != null && depth < closings.Length && closings[depth] == 0) closings[depth] = cursor;
                    if (depth == 0) break;
                }
                cursor++;
            }
            if (inString || inQuotedQualifier || structuredDepth != 0 || depth != 0) return false;
            argumentsLength = cursor++ - argumentsStart;
            return true;
        }

        internal static bool TryParseArithmetic(string formula, out ExcelFormulaBinaryExpressionSyntax? expression) =>
            TryParseBinary(formula, new[] { "+", "-", "*", "/" }, out expression);

        internal static bool TryParseComparison(string formula, out ExcelFormulaBinaryExpressionSyntax? expression) =>
            TryParseBinary(formula, new[] { ">=", "<=", "<>", "=", ">", "<" }, out expression);

        private static bool TryParseBinary(
            string formula,
            IReadOnlyList<string> operators,
            out ExcelFormulaBinaryExpressionSyntax? expression) {
            expression = null;
            if (formula == null) return false;
            int start = 0;
            int end = formula.Length;
            while (start < end && char.IsWhiteSpace(formula[start])) start++;
            if (start < end && formula[start] == '=') {
                start++;
                while (start < end && char.IsWhiteSpace(formula[start])) start++;
            }
            while (end > start && char.IsWhiteSpace(formula[end - 1])) end--;
            if (start >= end) return false;

            int parenthesisDepth = 0;
            int bracketDepth = 0;
            bool inString = false;
            bool inQuotedQualifier = false;
            int operatorStart = -1;
            string? selectedOperator = null;
            for (int cursor = start; cursor < end; cursor++) {
                char current = formula[cursor];
                if (inString) {
                    if (current == '"') {
                        if (cursor + 1 < end && formula[cursor + 1] == '"') { cursor++; continue; }
                        inString = false;
                    }
                    continue;
                }
                if (inQuotedQualifier) {
                    if (current == '\'') {
                        if (cursor + 1 < end && formula[cursor + 1] == '\'') { cursor++; continue; }
                        inQuotedQualifier = false;
                    }
                    continue;
                }
                if (current == '"') { inString = true; continue; }
                if (bracketDepth > 0 && current == '\'') {
                    if (cursor + 1 < end) cursor++;
                    continue;
                }
                if (current == '\'') { inQuotedQualifier = true; continue; }
                if (current == '[') { bracketDepth++; continue; }
                if (current == ']' && bracketDepth > 0) { bracketDepth--; continue; }
                if (bracketDepth > 0) continue;
                if (current == '(') { parenthesisDepth++; continue; }
                if (current == ')') {
                    if (parenthesisDepth == 0) return false;
                    parenthesisDepth--;
                    continue;
                }
                if (parenthesisDepth != 0) continue;

                string? found = null;
                foreach (string candidate in operators) {
                    if (cursor + candidate.Length <= end
                        && string.Compare(formula, cursor, candidate, 0, candidate.Length, StringComparison.Ordinal) == 0) {
                        found = candidate;
                        break;
                    }
                }
                if (found == null || IsUnarySign(formula, start, cursor, found)) continue;
                if (operatorStart >= 0) return false;
                operatorStart = cursor;
                selectedOperator = found;
                cursor += found.Length - 1;
            }
            if (inString || inQuotedQualifier || bracketDepth != 0 || parenthesisDepth != 0
                || operatorStart < 0 || selectedOperator == null) return false;
            string left = formula.Substring(start, operatorStart - start).Trim();
            string right = formula.Substring(operatorStart + selectedOperator.Length, end - operatorStart - selectedOperator.Length).Trim();
            if (left.Length == 0 || right.Length == 0) return false;
            expression = new ExcelFormulaBinaryExpressionSyntax(left, selectedOperator, right);
            return true;
        }

        private static bool IsUnarySign(string formula, int start, int position, string value) {
            if (value != "+" && value != "-") return false;
            int previous = position - 1;
            while (previous >= start && char.IsWhiteSpace(formula[previous])) previous--;
            return previous < start || formula[previous] == '(' || formula[previous] == ','
                || formula[previous] == '+' || formula[previous] == '-' || formula[previous] == '*'
                || formula[previous] == '/' || formula[previous] == '^' || formula[previous] == '='
                || formula[previous] == '<' || formula[previous] == '>';
        }

        private static void SkipWhitespace(string value, ref int cursor) {
            while (cursor < value.Length && char.IsWhiteSpace(value[cursor])) cursor++;
        }

        private static bool IsNameStart(char value) => value == '_' || char.IsLetter(value);
        private static bool IsNamePart(char value) =>
            IsNameStart(value) || char.IsDigit(value) || value == '.' ||
            CharUnicodeInfo.GetUnicodeCategory(value) is UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark;
    }
}
