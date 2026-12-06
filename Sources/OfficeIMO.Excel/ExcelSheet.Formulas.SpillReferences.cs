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
            if (expression[0] != '_' || !expression.StartsWith("_xlfn.ANCHORARRAY(", StringComparison.OrdinalIgnoreCase)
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
            if (!TryParseQualifiedFormulaCellReference(anchor, out sheet, out int row, out int column)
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

        private static bool ContainsSpillReference(string expression) {
            if (expression.IndexOf('#') < 0 && expression.IndexOf("_xlfn.ANCHORARRAY", StringComparison.OrdinalIgnoreCase) < 0)
                return false;
            return ExcelFormulaSyntaxTree.Parse(expression).Nodes.Any(node =>
                node is ExcelFormulaReferenceSyntax reference && reference.Text.EndsWith("#", StringComparison.Ordinal)
                || node is ExcelFormulaFunctionSyntax function && function.Name.Equals("_xlfn.ANCHORARRAY", StringComparison.OrdinalIgnoreCase));
        }
    }
}
