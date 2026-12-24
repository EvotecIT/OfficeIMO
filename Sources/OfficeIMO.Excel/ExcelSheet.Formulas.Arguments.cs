using System.Globalization;
using System.Text;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryResolveTextArgumentValues(IEnumerable<string> tokens, out List<string> values, out string? errorCode) {
            values = new List<string>();
            errorCode = null;
            int remainingCellBudget = MaxResolvedFormulaRangeCells;
            foreach (string token in tokens) {
                if (token.Length == 0) { values.Add(string.Empty); continue; }
                if (TryResolveFormulaRange(token, out var rangeValues, ref remainingCellBudget, out bool isReference)) {
                    foreach (var rangeValue in GetStoredValues(rangeValues)) {
                        if (rangeValue.IsUnresolvedFormula) { values.Clear(); return false; }
                        if (rangeValue.IsError) { errorCode ??= rangeValue.ErrorCode; continue; }
                        values.Add(FormulaValueToText(rangeValue));
                    }
                    if (rangeValues is FormulaSparseRange sparse) AddRepeatedRowTexts(sparse, values);
                    continue;
                }
                if (isReference) { values.Clear(); return false; }
                if (!TryResolveFormulaArgument(token, out FormulaArgumentValue value) || value.IsUnresolvedFormula) {
                    values.Clear();
                    return false;
                }
                if (value.IsError) { errorCode ??= value.ErrorCode; continue; }
                values.Add(FormulaValueToText(value));
            }
            return true;
        }

        // The equal rows after the last stored one. More texts than a cell holds characters give the same result whether they are
        // empty or not: too long with a delimiter or text, and nothing without.
        private static void AddRepeatedRowTexts(FormulaSparseRange range, List<string> values) {
            string[] row = range.Stored.Skip(range.Stored.Count - range.Columns).Where(value => !value.IsError).Select(FormulaValueToText).ToArray();
            if (row.Length == 0) return;
            int filled = row.Count(text => text.Length > 0);
            int needed = filled == 0 ? 32768 / row.Length + 1 : 32768;
            for (int repeat = Math.Min(range.Rows - range.StoredRows, needed); repeat > 0; repeat--) values.AddRange(row);
        }

        private bool TryResolveTextArgument(string token, out string text) {
            text = string.Empty;
            if (token.Length == 0) return true;
            if (!TryResolveFormulaArgument(token, out FormulaArgumentValue value)) {
                return false;
            }

            if (value.IsUnresolvedFormula) {
                return false;
            }
            // Keep the typed error in this expression's scope while the caller
            // qualifies its remaining arguments. It must never become ordinary text.
            if (value.IsError && !_formulaReferenceError.IsError) _formulaReferenceError = value;

            text = FormulaValueToText(value);
            return true;
        }

        private bool TryGetTextWholeNumberArgument(string token, out int number) {
            if (!TryGetLookupIntegerArgument(token, out number, out FormulaArgumentValue error)) return false;
            if (error.IsError) {
                if (!_formulaReferenceError.IsError) _formulaReferenceError = error;
                // A harmless positive selector lets the owner qualify the other
                // operands before the expression publishes the pending error.
                number = 1;
            }
            return true;
        }

        private bool TryResolveBooleanArgument(string token, out bool value) {
            string trimmed = token.Trim();
            if (trimmed.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) {
                value = true;
                return true;
            }

            if (trimmed.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) {
                value = false;
                return true;
            }

            if (TryEvaluateFormulaOrNumeric(trimmed, out double numeric)) {
                value = Math.Abs(numeric) >= double.Epsilon;
                return true;
            }

            value = false;
            return false;
        }

        private static string FormulaValueToText(FormulaArgumentValue value) {
            if (value.IsError) return value.ErrorCode ?? string.Empty;
            if (value.IsBoolean) return value.Number == 0 ? "FALSE" : "TRUE";
            if (value.Number.HasValue && value.SourceCellKind != ExcelCellDataKind.Text)
                return SpreadsheetNumberText.FormatInvariant(value.Number.Value);
            return value.Text ?? string.Empty;
        }

        private bool TryResolveFormulaArgument(string token, out FormulaArgumentValue value, bool allowScalarExpression = true) {
            string trimmed = token.Trim();
            if (allowScalarExpression) return TryEvaluateFormulaValue(trimmed, out value);
            if (_formulaLexicalScope != null && TryGetLexicalValue(trimmed, out FormulaLexicalValue lexical)) {
                if (lexical.Reference is { } bounds) {
                    var (source, top, left, bottom, right) = bounds;
                    value = default;
                    if (top != bottom || left != right) return false;
                    value = ResolveFormulaDependency(source, top, left);
                    return true;
                }
                value = lexical.Scalar;
                return lexical.Array == null || lexical.Array.Length == 1;
            }
            // A built-in call is no literal, name or reference unless it selects one.
            if (ExcelFormulaExpressionParser.TryParseSupportedFunctionCall(trimmed, out ExcelFormulaFunctionCallSyntax? call)
                && !call!.CanReturnReference) {
                return TryEvaluateFormulaValue(trimmed, out value, allowScalarExpression: false);
            }
            if (ExcelFormulaExpressionParser.TryParseTextLiteral(trimmed, out string literalText)) {
                value = new FormulaArgumentValue(null, literalText);
                return true;
            }

            if (trimmed.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) {
                value = FormulaArgumentValue.Boolean(true);
                return true;
            }

            if (trimmed.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) {
                value = FormulaArgumentValue.Boolean(false);
                return true;
            }

            if (TryParseFormulaErrorLiteral(trimmed, out string errorCode)) {
                value = FormulaArgumentValue.Error(errorCode);
                return true;
            }

            if (TryParseQualifiedFormulaCellReference(trimmed, out ExcelSheet sheet, out int row, out int column)) {
                value = ResolveFormulaDependency(sheet, row, column);
                return true;
            }

            if (TryResolveFormulaRangeReference(trimmed, out ExcelSheet rangeSheet, out int r1, out int c1, out int r2, out int c2)
                && r1 == r2
                && c1 == c2) {
                value = ResolveFormulaDependency(rangeSheet, r1, c1);
                return true;
            }

            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out double numeric) && IsFinite(numeric)) {
                value = new FormulaArgumentValue(numeric, trimmed);
                return true;
            }

            if (TryResolveDefinedNameConstant(trimmed, out value)) return true;

            if (TryEvaluateFormulaValue(trimmed, out value, allowScalarExpression: false)) {
                return true;
            }

            value = default;
            return false;
        }

        private static bool FormulaValuesEqual(FormulaArgumentValue left, FormulaArgumentValue right) {
            if (left.Number.HasValue && right.Number.HasValue) {
                return left.Number.Value == right.Number.Value;
            }

            string leftText = left.Text ?? (left.Number.HasValue ? InvariantNumberText.Get(left.Number.Value) : string.Empty);
            string rightText = right.Text ?? (right.Number.HasValue ? InvariantNumberText.Get(right.Number.Value) : string.Empty);
            return string.Equals(leftText, rightText, StringComparison.OrdinalIgnoreCase);
        }

        private bool TryResolveFormulaArguments(string args, out List<FormulaArgumentValue> values,
            bool skipBlankScalarReferences = false, bool coerceScalarValues = true, bool allowThreeDimensionalRanges = false,
            bool keepBlankPositions = false) =>
            TryResolveFormulaArguments(args, out values, out _, allowThreeDimensionalRanges, skipBlankScalarReferences, coerceScalarValues,
                keepBlankPositions);

        private bool TryResolveFormulaArguments(string args, out List<FormulaArgumentValue> values,
            out bool usedThreeDimensionalRange, bool allowThreeDimensionalRanges,
            bool skipBlankScalarReferences = false, bool coerceScalarValues = true, bool keepBlankPositions = false) {
            usedThreeDimensionalRange = false;
            IReadOnlyList<string> tokens = SplitFormulaArguments(args);
            values = new List<FormulaArgumentValue>(tokens.Count);
            int remainingCellBudget = MaxResolvedFormulaRangeCells;
            long rangePositions = 0;
            for (int tokenIndex = 0; tokenIndex < tokens.Count; tokenIndex++) {
                string trimmed = tokens[tokenIndex];
                if (trimmed.Length == 0) {
                    // An aggregate counts an omitted argument as zero.
                    if (coerceScalarValues) values.Add(FormulaArgumentValue.FromNumber(0d));
                    continue;
                }
                bool directSheetSpan = allowThreeDimensionalRanges && MayBeDirectFormulaSheetSpan(trimmed);
                if (directSheetSpan) {
                    if (TryResolveThreeDimensionalArgument(trimmed, values, ref remainingCellBudget, out bool isSheetSpan)) {
                        usedThreeDimensionalRange = true;
                        continue;
                    }
                    if (isSheetSpan) { values.Clear(); return false; }
                }

                if (TryResolveFormulaRange(trimmed, out var rangeValues, ref remainingCellBudget, out bool isReference,
                    coerceResultScalars: coerceScalarValues)) {
                    // Integer aggregates ignore an empty direct cell argument.
                    // The same empty position inside a range remains a zero operand.
                    // Resolve and charge the reference before filtering its value.
                    if (skipBlankScalarReferences && rangeValues.Count == 1
                        && !rangeValues[0].HasValue && !rangeValues[0].IsUnresolvedFormula
                        && !rangeValues[0].IsUnevaluatedFormulaCache
                        && TryParseQualifiedFormulaCellReference(trimmed, out _, out _, out _)) continue;
                    if (keepBlankPositions) {
                        // The caller counts positions, so the blank rows an aggregate skips stay in the list.
                        rangePositions += rangeValues is FormulaSparseRange sparse ? (long)sparse.Rows * sparse.Columns : rangeValues.Count;
                        if (rangePositions > MaxResolvedFormulaRangeCells) { values.Clear(); return false; }
                        values.AddRange(rangeValues);
                    } else {
                        values.AddRange(GetAggregateValues(rangeValues));
                    }
                    continue;
                }
                // A recognized reference that exceeds the shared budget must
                // not be resolved again through the scalar fallback.
                if (isReference) { values.Clear(); return false; }

                if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out double numeric) && IsFinite(numeric)) {
                    values.Add(new FormulaArgumentValue(numeric, trimmed));
                    continue;
                }

                if (allowThreeDimensionalRanges && !directSheetSpan) {
                    if (TryResolveThreeDimensionalArgument(trimmed, values, ref remainingCellBudget, out bool isSheetSpan)) {
                        usedThreeDimensionalRange = true;
                        continue;
                    }
                    if (isSheetSpan) { values.Clear(); return false; }
                }

                if (TryResolveFormulaArgument(trimmed, out var argumentValue)) {
                    values.Add(coerceScalarValues ? CoerceScalarAggregateArgument(argumentValue) : argumentValue);
                    continue;
                }

                if (TryResolveUnionValues(trimmed, out List<FormulaArgumentValue> unionValues, ref remainingCellBudget, keepBlankPositions)) {
                    if (keepBlankPositions && (rangePositions += unionValues.Count) > MaxResolvedFormulaRangeCells) { values.Clear(); return false; }
                    values.AddRange(unionValues);
                    continue;
                }

                values.Clear();
                return false;
            }

            return true;
        }

        /// <summary>
        /// Reads text written as an argument of an aggregate as the number, date or time it spells. Other text is an error,
        /// while text in a referenced cell or an array is left out.
        /// </summary>
        private FormulaArgumentValue CoerceScalarAggregateArgument(FormulaArgumentValue value) {
            if (value.SourceCellKind != null) return value;
            value = NormalizeLookupResult(value);
            if (value.Number.HasValue || value.IsError || value.IsUnresolvedFormula || value.Text is not string text) return value;
            text = text.Trim();
            return TryParseValueFormattedNumber(text, out double number) || TryParseValueCalendarText(text, out number)
                || TryParseValueTimeText(text, out number)
                ? new FormulaArgumentValue(number, value.Text, isUnevaluatedFormulaCache: value.IsUnevaluatedFormulaCache)
                : FormulaArgumentValue.Error("#VALUE!");
        }

        /// <summary>
        /// Splits an argument list. An omitted argument keeps its position as empty text, and a call without any
        /// arguments has none, or one empty argument with <paramref name="preserveEmpty"/>.
        /// </summary>
        private static IReadOnlyList<string> SplitFormulaArguments(string args, bool preserveEmpty = false) {
            if (!preserveEmpty && string.IsNullOrWhiteSpace(args)) return Array.Empty<string>();
            ExcelFormulaSyntaxCache? cache = ExcelFormulaSyntaxCache.Current;
            if (cache == null) return SplitFormulaArgumentsCore(args);
            ExcelFormulaSyntaxCache.Entry entry = cache.Get(args);
            if (entry.Arguments is { } known) return known;
            IReadOnlyList<string> split = SplitFormulaArgumentsCore(args);
            return entry.Arguments = split as string[] ?? ((List<string>)split).ToArray();
        }

        private static IReadOnlyList<string> SplitFormulaArgumentsCore(string args) {
            var tokens = new List<string>();
            int tokenStart = 0;
            int depth = 0;
            int bracketDepth = 0;
            int arrayDepth = 0;
            bool inString = false;
            bool inQuotedQualifier = false;

            for (int index = 0; index < args.Length; index++) {
                char ch = args[index];
                if (!inString && bracketDepth > 0 && ch == '\'' && index + 1 < args.Length) {
                    index++;
                    continue;
                }
                if (!inString && bracketDepth == 0 && ch == '\'') {
                    if (inQuotedQualifier && index + 1 < args.Length && args[index + 1] == '\'') {
                        index++;
                    } else {
                        inQuotedQualifier = !inQuotedQualifier;
                    }
                    continue;
                }
                if (inQuotedQualifier) continue;
                if (bracketDepth == 0 && ch == '"') {
                    if (inString && index + 1 < args.Length && args[index + 1] == '"') {
                        index++;
                        continue;
                    }

                    inString = !inString;
                    continue;
                }

                if (!inString && ch == '(') {
                    depth++;
                    continue;
                }

                if (!inString && ch == ')') {
                    depth--;
                    if (depth < 0) {
                        return Array.Empty<string>();
                    }

                    continue;
                }

                if (!inString && ch == '[') {
                    bracketDepth++;
                    continue;
                }

                if (!inString && ch == ']') {
                    bracketDepth--;
                    if (bracketDepth < 0) {
                        return Array.Empty<string>();
                    }

                    continue;
                }

                if (!inString && bracketDepth == 0 && (ch == '{' || ch == '}')) {
                    arrayDepth += ch == '{' ? 1 : -1;
                    if (arrayDepth < 0 || arrayDepth > 1) return Array.Empty<string>();
                }

                if (!inString && ch == ',' && depth == 0 && bracketDepth == 0 && arrayDepth == 0) {
                    AddToken(tokens, args, tokenStart, index);
                    tokenStart = index + 1;
                    continue;
                }

            }

            if (depth != 0 || bracketDepth != 0 || arrayDepth != 0 || inString || inQuotedQualifier) {
                return Array.Empty<string>();
            }

            AddToken(tokens, args, tokenStart, args.Length);
            return tokens;
        }

        /// <summary>Adds the trimmed argument between two top-level separators; every argument character is kept as written.</summary>
        private static void AddToken(List<string> tokens, string args, int start, int end) {
            while (start < end && char.IsWhiteSpace(args[start])) start++;
            while (end > start && char.IsWhiteSpace(args[end - 1])) end--;
            tokens.Add(start == 0 && end == args.Length ? args : args.Substring(start, end - start));
        }

    }
}
