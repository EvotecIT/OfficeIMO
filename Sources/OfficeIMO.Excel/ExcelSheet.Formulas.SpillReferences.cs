namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        private static bool TryGetSpillAnchorOperand(string expression, out string anchor) {
            if (expression.Length != 0 && (expression[expression.Length - 1] == '#' || expression[0] == '_'))
                return TryParseSpillAnchorOperand(expression, out anchor);
            anchor = string.Empty;
            return false;
        }

        private static bool TryParseSpillAnchorOperand(string expression, out string anchor) {
            anchor = string.Empty;
            if (expression[expression.Length - 1] == '#') {
                if (!ExcelFormulaReferenceRewriter.TryReadReferenceAt(expression, 0, out ExcelFormulaReferenceCandidate? candidate)
                    || candidate!.Length != expression.Length || !candidate.HasSpill
                    || candidate.Reference.Kind != ExcelReferenceKind.Cell) return false;
                anchor = expression.Substring(0, expression.Length - 1);
                return true;
            }
            if (expression[0] != '_' || !expression.StartsWith("_xlfn.ANCHORARRAY", StringComparison.OrdinalIgnoreCase)
                || !ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)
                || !call!.Name.Equals("_xlfn.ANCHORARRAY", StringComparison.OrdinalIgnoreCase)) return false;
            anchor = call.Arguments;
            return true;
        }

        private bool TryResolveSpillReference(string anchor, out ExcelSheet sheet, out DynamicArrayPlan plan,
            out FormulaArgumentValue error) {
            error = default;
            plan = null!;
            sheet = this;
            string operand = anchor.Trim();
            int qualifierEnd = operand.LastIndexOf("!#", StringComparison.Ordinal);
            if (TryParseFormulaErrorLiteral(operand, out string errorCode)
                || qualifierEnd > 0 && TryParseFormulaErrorLiteral(operand.Substring(qualifierEnd + 1), out errorCode)) {
                error = FormulaArgumentValue.Error(errorCode);
                return false;
            }
            if (!TryResolveSpillAnchorCell(anchor, out sheet, out int row, out int column, out error)
                || sheet._formulaEvaluationCache == null) return false;

            ExcelFormulaCell cell = sheet.GetFormulaCell(row, column);
            if (!sheet.GetFixedArraySheetIndex().DynamicByCell.ContainsKey(cell)) {
                // A dynamic array that this evaluator cannot calculate has an
                // unknown shape. Preserve dependent caches in that case.
                object? metadata = null;
                if (cell.HasCellMetaIndex && cell.FormulaKind == ExcelFormulaKind.Array
                    && sheet.IsDynamicArrayFormula(cell, ref metadata)) return false;
                error = FormulaArgumentValue.Error("#REF!");
                return false;
            }
            if (!sheet.TryEvaluateFormulaCellValue(cell, out FormulaArgumentValue value)
                || value.IsUnevaluatedFormulaCache || !sheet.TryGetDynamicArrayPlan(cell, out plan)) return false;
            if (plan.Array != null) return true;
            error = value;
            return false;
        }

        /// <summary>
        /// Finds the cell a spill reference starts from: a cell in any number of parentheses, or a function that returns
        /// one. A reference to several cells or areas is no anchor and gives <c>#REF!</c>.
        /// </summary>
        private bool TryResolveSpillAnchorCell(string anchor, out ExcelSheet sheet, out int row, out int column, out FormulaArgumentValue error) {
            error = default;
            if (TryParseQualifiedFormulaCellReference(anchor, out sheet, out row, out column)) return true;
            string operand = StripReferenceParentheses(anchor);
            if (SplitFormulaArguments(operand).Count < 2) {
                if (!TryResolveFormulaRangeReferenceWithError(operand, out sheet, out row, out column, out int bottom, out int right, out error))
                    return false;
                if (row == bottom && column == right) return true;
            }
            error = FormulaArgumentValue.Error("#REF!");
            return false;
        }

        private static string StripReferenceParentheses(string expression) {
            string operand = expression.Trim();
            while (operand.Length > 2 && operand[0] == '('
                && ExcelFormulaExpressionParser.TryParseFunctionCall("AREAS" + operand, out ExcelFormulaFunctionCallSyntax? group))
                operand = group!.Arguments.Trim();
            return operand;
        }

        /// <summary>Reads the operand of the implicit intersection operator, which files store as a call to SINGLE.</summary>
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        private static bool TryGetIntersectionOperand(string expression, out string operand) {
            operand = string.Empty;
            return expression.Length != 0 && expression[0] == '_' && TryParseIntersectionOperand(expression, out operand);
        }

        private static bool TryParseIntersectionOperand(string expression, out string operand) {
            operand = string.Empty;
            if (!expression.StartsWith("_xlfn.SINGLE", StringComparison.OrdinalIgnoreCase)
                || !ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)
                || !call!.Name.Equals("_xlfn.SINGLE", StringComparison.OrdinalIgnoreCase)) return false;
            operand = call.Arguments;
            return true;
        }

        /// <summary>
        /// Reduces an operand of <c>@</c> to one value: a range gives its cell in the formula's row or column, a calculated
        /// array its first element, and anything else itself.
        /// </summary>
        private bool TryEvaluateImplicitIntersection(string expression, out FormulaArgumentValue result) {
            if (TryIntersectRange(expression.Trim(), out result, out _)) return true;
            string operand = StripReferenceParentheses(expression);
            for (int depth = 0; depth < 32 && TrySelectRangeBranch(operand, out string branch); depth++) operand = StripReferenceParentheses(branch);
            if (TryIntersectRange(operand, out result, out bool isRange) || isRange) return !result.IsUnresolvedFormula;
            using var arrayFormula = new FormulaArrayModeScope(FormulaArrayMode.ArrayFormula);
            if (!TryEvaluateArrayValue(operand, 0, out FormulaArrayValue array, preserveScalarValue: true)) return false;
            result = array.First;
            return !result.IsUnresolvedFormula;
        }

        private static bool ContainsSpillReference(string expression) {
            if (expression.IndexOf('#') < 0 && expression.IndexOf("_xlfn.ANCHORARRAY", StringComparison.OrdinalIgnoreCase) < 0)
                return false;
            return ExcelFormulaSyntaxTree.Parse(expression).Nodes.Any(node =>
                node is ExcelFormulaReferenceSyntax reference && reference.Text.EndsWith("#", StringComparison.Ordinal)
                || node is ExcelFormulaFunctionSyntax function && function.Name.Equals("_xlfn.ANCHORARRAY", StringComparison.OrdinalIgnoreCase));
        }
    }
}
