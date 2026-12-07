namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsTrimRangeFunction(string function) =>
            function is "TRIMRANGE" or "_TRO_LEADING" or "_TRO_TRAILING" or "_TRO_ALL";

        private bool TryResolveTrimmedReferenceCall(ExcelFormulaFunctionCallSyntax call,
            out TrimSource trimmed, out FormulaArgumentValue error) {
            trimmed = default;
            error = default;
            if (!TryReadTrimRangeArguments(call, 0, out string operand, out int rows, out int columns, out FormulaArrayValue? failure))
                return false;
            if (failure != null) { error = failure.Values[0]; return true; }
            if (!TryFindTrimSourceReference(operand, out TrimSource range, out error)) return false;
            return error.IsError || TryTrimSourceReference(range, rows, columns, out trimmed, out error);
        }

        private bool TryEvaluateIsReference(string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 1 || string.IsNullOrWhiteSpace(tokens[0])) return false;

            FormulaArgumentValue previous = _formulaReferenceError;
            _formulaReferenceError = default;
            try {
                bool isReference = TryResolveFormulaRangeReference(tokens[0], out _, out _, out _, out _, out _);
                if (!isReference && !_formulaReferenceError.IsError
                    && (!TryResolveFormulaArgument(tokens[0], out FormulaArgumentValue value) || value.IsUnresolvedFormula)) return false;
                result = FormulaArgumentValue.Boolean(isReference);
                return true;
            } finally {
                _formulaReferenceError = previous;
            }
        }

        private bool TryEvaluateTrimRange(ExcelFormulaFunctionCallSyntax call, int depth, out FormulaArrayValue array) {
            array = null!;
            if (!TryReadTrimRangeArguments(call, depth, out string operand, out int rows, out int columns, out FormulaArrayValue? error)) return false;
            if (error != null) { array = error; return true; }
            if (TryFindTrimSourceReference(operand, out TrimSource range, out FormulaArgumentValue nameError)) {
                if (nameError.IsError) { array = ArrayError(nameError.ErrorCode!); return true; }
                if (!TryTrimSourceReference(range, rows, columns, out TrimSource trimmed, out FormulaArgumentValue referenceError)) return false;
                if (referenceError.IsError) { array = ArrayError(referenceError.ErrorCode!); return true; }
                return TryReadTrimSourceCells(trimmed, out array);
            }

            if (!TryEvaluateArrayValue(operand, depth + 1, out FormulaArrayValue input,
                preserveScalarValue: true, preserveTransposeBlanks: true)) return false;
            if (input.Values.Any(value => value.IsUnresolvedFormula)) return false;
            if (rows == 0 && columns == 0) { array = input; return true; }
            var extent = new TrimExtent();
            for (int row = 0; row < input.Rows; row++)
                for (int column = 0; column < input.Columns; column++)
                    if (input.Values[row * input.Columns + column].HasValue) extent.Include(row, column);
            if (!extent.HasValue) { array = ArrayError("#REF!"); return true; }

            int top = (rows & 1) != 0 ? extent.Top : 0;
            int left = (columns & 1) != 0 ? extent.Left : 0;
            int bottom = (rows & 2) != 0 ? extent.Bottom : input.Rows - 1;
            int right = (columns & 2) != 0 ? extent.Right : input.Columns - 1;
            int height = bottom - top + 1, width = right - left + 1;
            var values = new FormulaArgumentValue[height * width];
            for (int row = 0; row < height; row++)
                Array.Copy(input.Values, (top + row) * input.Columns + left, values, row * width, width);
            array = new FormulaArrayValue(height, width, values);
            return true;
        }

        private bool TryReadTrimRangeArguments(ExcelFormulaFunctionCallSyntax call, int depth,
            out string operand, out int rows, out int columns, out FormulaArrayValue? error) {
            operand = string.Empty;
            error = null;
            string function = GetArrayFunctionName(call.Name);
            rows = columns = function == "_TRO_LEADING" ? 1 : function == "_TRO_TRAILING" ? 2 : 3;
            IReadOnlyList<string> tokens = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
            if (tokens.Count == 0 || tokens.Count > (function == "TRIMRANGE" ? 3 : 1)
                || string.IsNullOrWhiteSpace(tokens[0])) return false;
            operand = tokens[0];
            if (tokens.Count > 1 && !TryReadTrimSide(tokens[1], depth, ref rows, out error)) return false;
            return error != null || tokens.Count < 3 || TryReadTrimSide(tokens[2], depth, ref columns, out error);
        }

        private bool TryReadTrimSide(string token, int depth, ref int mask, out FormulaArrayValue? error) {
            error = null;
            if (string.IsNullOrWhiteSpace(token)) return true;
            if (!TryEvaluateArrayValue(token, depth + 1, out FormulaArrayValue option, preserveScalarValue: true)) return false;
            if (option.Values.Length != 1) {
                var errors = new FormulaArgumentValue[option.Values.Length];
                for (int index = 0; index < errors.Length; index++) errors[index] = FormulaArgumentValue.Error("#VALUE!");
                error = new FormulaArrayValue(option.Rows, option.Columns, errors);
                return true;
            }

            FormulaArgumentValue value = option.Values[0];
            if (value.IsUnresolvedFormula) return false;
            if (value.IsError) error = ArrayError(value.ErrorCode!);
            else if (!TryGetTrimMask(value, out mask)) error = ArrayError("#VALUE!");
            return true;
        }

        private static bool TryGetTrimMask(FormulaArgumentValue value, out int mask) {
            mask = 0;
            double number = value.Number.GetValueOrDefault();
            if (value.HasValue && !value.Number.HasValue
                && !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.Text,
                    System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out number)) return false;
            if (number < 0 || number > 3 || number != Math.Truncate(number)) return false;
            mask = (int)number;
            return true;
        }

        private bool TryFindTrimSourceReference(string token, out TrimSource range, out FormulaArgumentValue error) {
            range = default;
            error = default;
            if (TryGetLexicalValue(token, out FormulaLexicalValue lexical)) {
                if (lexical.Reference is not { } localRange) return false;
                range = new TrimSource(localRange.Sheet, localRange.Top, localRange.Left, localRange.Bottom, localRange.Right);
                return true;
            }
            if (TryParseQualifiedFormulaRange(token, out ExcelSheet referenceSheet, out int top, out int left, out int bottom, out int right)
                || TryParseQualifiedFormulaWholeRange(token, null, out referenceSheet, out top, out left, out bottom, out right, out _)) {
                range = new TrimSource(referenceSheet, top, left, bottom, right);
                return true;
            }
            if (TryParseQualifiedFormulaCellReference(token, out referenceSheet, out top, out left)) {
                range = new TrimSource(referenceSheet, top, left, top, left);
                return true;
            }
            if (!TrySplitQualifiedReference(token, out _, out string name) || !IsFormulaDefinedNameToken(name)
                || !TryGetDefinedNameReference(GetFormulaDefinedNameCatalog(), token,
                    out ExcelSheet nameSheet, out string expression, out _)) return false;
            if (ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? call)
                && IsTrimRangeFunction(GetArrayFunctionName(call!.Name))) {
                // Stored trim references bind a reference. A range name by itself in this argument caches #REF!.
                if (!nameSheet.TryReadTrimRangeArguments(call, 0, out string operand, out int rows, out int columns, out FormulaArrayValue? failure))
                    return false;
                if (failure != null) { error = failure.Values[0]; return true; }
                if (nameSheet.TryParseQualifiedFormulaRange(operand, out referenceSheet, out top, out left, out bottom, out right))
                    return TryTrimSourceReference(new TrimSource(referenceSheet, top, left, bottom, right), rows, columns, out range, out error);
            }
            error = FormulaArgumentValue.Error("#REF!");
            return true;
        }

        private bool TryTrimSourceReference(TrimSource source, int rows, int columns, out TrimSource trimmed, out FormulaArgumentValue error) {
            trimmed = source;
            error = default;
            if (rows == 0 && columns == 0) return true;
            var extent = new TrimExtent();
            if (TryGetFormulaRangeCellCount(source.Top, source.Left, source.Bottom, source.Right, out _)) {
                int budget = MaxResolvedFormulaRangeCells;
                int width = source.Right - source.Left + 1;
                if (!TryReadFormulaRangeValues(source.Sheet, source.Top, source.Left, source.Bottom, source.Right,
                    out var values, ref budget) || ContainsUnresolvedFormula(values)) return false;
                for (int index = 0; index < values.Count; index++)
                    if (values[index].HasValue) extent.Include(source.Top + index / width, source.Left + index % width);
            } else {
                int budget = MaxResolvedFormulaRangeCells;
                foreach (ExcelFormulaCell cell in source.Sheet.EnumerateStoredFormulaCells()) {
                    if (budget-- <= 0) return false;
                    if (!cell.Record!.TryGetPosition(out int row, out int column) || row < source.Top || row > source.Bottom
                        || column < source.Left || column > source.Right || !cell.HasContent) continue;
                    FormulaArgumentValue value = ResolveFormulaDependency(source.Sheet, row, column);
                    if (value.IsUnresolvedFormula) return false;
                    if (value.HasValue) extent.Include(row, column);
                }
                if (source.Sheet._formulaEvaluationCache != null) {
                    FixedArraySheetIndex index = source.Sheet.GetFixedArraySheetIndex();
                    foreach (var child in index.DynamicCells) {
                        if (index.Cells.TryGetValue(child.Key, out ExcelFormulaCell stored) && stored.HasContent) continue;
                        if (budget-- <= 0) return false;
                        int row = (int)(child.Key >> 15), column = (int)(child.Key & 0x7fff);
                        if (row >= source.Top && row <= source.Bottom && column >= source.Left && column <= source.Right
                            && child.Value.HasValue) extent.Include(row, column);
                    }
                }
            }

            if (!extent.HasValue) { error = FormulaArgumentValue.Error("#REF!"); return true; }
            trimmed = new TrimSource(source.Sheet, (rows & 1) != 0 ? extent.Top : source.Top,
                (columns & 1) != 0 ? extent.Left : source.Left, (rows & 2) != 0 ? extent.Bottom : source.Bottom,
                (columns & 2) != 0 ? extent.Right : source.Right);
            return true;
        }

        private bool TryReadTrimSourceCells(TrimSource source, out FormulaArrayValue array) {
            array = null!;
            int budget = MaxResolvedFormulaRangeCells;
            if (!TryReadFormulaRangeValues(source.Sheet, source.Top, source.Left, source.Bottom, source.Right,
                out var values, ref budget) || ContainsUnresolvedFormula(values)) return false;
            // The authored array path normalizes its buffer in place. Keep the pass's reference cache immutable.
            array = new FormulaArrayValue(source.Bottom - source.Top + 1, source.Right - source.Left + 1, values.ToArray());
            return true;
        }

        private readonly struct TrimSource {
            internal TrimSource(ExcelSheet sheet, int top, int left, int bottom, int right) {
                Sheet = sheet; Top = top; Left = left; Bottom = bottom; Right = right;
            }
            internal ExcelSheet Sheet { get; }
            internal int Top { get; }
            internal int Left { get; }
            internal int Bottom { get; }
            internal int Right { get; }
        }

        private struct TrimExtent {
            internal int Top, Left, Bottom, Right;
            internal bool HasValue;

            internal void Include(int row, int column) {
                if (!HasValue) {
                    Top = Bottom = row;
                    Left = Right = column;
                    HasValue = true;
                    return;
                }
                Top = Math.Min(Top, row);
                Left = Math.Min(Left, column);
                Bottom = Math.Max(Bottom, row);
                Right = Math.Max(Right, column);
            }
        }
    }
}
