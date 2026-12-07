namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsArrayReshapeFunction(string name) =>
            name is "TOCOL" or "TOROW" or "WRAPROWS" or "WRAPCOLS" or "EXPAND";

        private bool TryEvaluateArrayReshape(string function, IReadOnlyList<string> args, int depth,
            out FormulaArrayValue array) {
            array = null!;
            int minimum = function is "TOCOL" or "TOROW" ? 1 : 2;
            int maximum = function == "EXPAND" ? 4 : 3;
            if (args.Count < minimum || args.Count > maximum
                || !TryEvaluateArrayValue(args[0], depth + 1, out FormulaArrayValue source, preserveScalarValue: true))
                return false;
            bool evaluated = function switch {
                "TOCOL" or "TOROW" => TryFlattenArray(source, args, function == "TOCOL", out array),
                "WRAPROWS" or "WRAPCOLS" => TryWrapArray(source, args, function == "WRAPCOLS", out array),
                _ => TryExpandArray(source, args, out array)
            };
            // Stale inputs may change which cells survive or how far the result spills.
            return evaluated && !(_formulaEvaluationDepthFrames?.Count > 0
                && _formulaEvaluationDepthFrames.Peek().UsedUnevaluatedFormulaCache);
        }

        private bool TryFlattenArray(FormulaArrayValue source, IReadOnlyList<string> args, bool toColumn,
            out FormulaArrayValue array) {
            array = null!;
            if (!TryArrayReshapePosition(args, 1, 0, out int ignore, out FormulaArgumentValue error)
                || !TryResolveArrayScanOrder(args, out bool scanByColumn, out FormulaArgumentValue scanError)) return false;
            if (error.IsError || scanError.IsError || ignore < 0 || ignore > 3) {
                array = ArrayError(error.ErrorCode ?? scanError.ErrorCode ?? "#VALUE!");
                return true;
            }

            var values = new List<FormulaArgumentValue>(source.Values.Length);
            for (int position = 0; position < source.Values.Length; position++) {
                int offset = scanByColumn ? (position % source.Rows) * source.Columns + position / source.Rows : position;
                FormulaArgumentValue value = source.Values[offset];
                if (((ignore & 1) != 0 && !value.HasValue) || ((ignore & 2) != 0 && value.IsError)) continue;
                values.Add(NormalizeArrayOutput(value));
            }
            if (values.Count == 0) array = ArrayError("#CALC!");
            else if (values.Count > (toColumn ? ExcelA1.MaxRows : ExcelA1.MaxColumns)) array = ArrayError("#NUM!");
            else array = new FormulaArrayValue(toColumn ? values.Count : 1, toColumn ? 1 : values.Count, values.ToArray());
            return true;
        }

        private bool TryResolveArrayScanOrder(IReadOnlyList<string> args, out bool scanByColumn, out FormulaArgumentValue error) {
            scanByColumn = false;
            error = default;
            if (args.Count <= 2 || string.IsNullOrWhiteSpace(args[2])) return true;
            if (!TryResolveFormulaArgument(args[2], out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
            if (value.IsError) error = value;
            else if (value.Number.HasValue) scanByColumn = value.Number.Value != 0;
            else if (value.HasValue && !bool.TryParse(value.Text, out scanByColumn)) error = FormulaArgumentValue.Error("#VALUE!");
            return true;
        }

        private bool TryWrapArray(FormulaArrayValue source, IReadOnlyList<string> args, bool byColumn,
            out FormulaArrayValue array) {
            array = null!;
            if (!TryArrayReshapePosition(args, 1, 0, out int size, out FormulaArgumentValue error)) return false;
            if (error.IsError || source.Rows > 1 && source.Columns > 1 || size < 1) {
                array = ArrayError(error.ErrorCode ?? (source.Rows > 1 && source.Columns > 1 ? "#VALUE!" : "#NUM!"));
                return true;
            }

            size = Math.Min(size, source.Values.Length);
            int groups = (source.Values.Length + size - 1) / size;
            int rows = byColumn ? size : groups, columns = byColumn ? groups : size;
            if (rows > ExcelA1.MaxRows || columns > ExcelA1.MaxColumns) {
                array = ArrayError("#NUM!");
                return true;
            }
            if (!TryGetFormulaRangeCellCount(1, 1, rows, columns, out int count)) return false;
            FormulaArgumentValue padding = default;
            if (count != source.Values.Length && !TryResolveArrayReshapePadding(args, 2, out padding)) return false;
            var values = new FormulaArgumentValue[count];
            for (int row = 0; row < rows; row++) {
                for (int column = 0; column < columns; column++) {
                    int input = byColumn ? column * rows + row : row * columns + column;
                    values[row * columns + column] = input < source.Values.Length
                        ? NormalizeArrayOutput(source.Values[input]) : padding;
                }
            }
            array = new FormulaArrayValue(rows, columns, values);
            return true;
        }

        private bool TryExpandArray(FormulaArrayValue source, IReadOnlyList<string> args, out FormulaArrayValue array) {
            array = null!;
            if (!TryArrayReshapePosition(args, 1, source.Rows, out int rows, out FormulaArgumentValue rowError)
                || !TryArrayReshapePosition(args, 2, source.Columns, out int columns, out FormulaArgumentValue columnError))
                return false;
            if (rowError.IsError || columnError.IsError || rows < source.Rows || columns < source.Columns) {
                array = ArrayError(rowError.ErrorCode ?? columnError.ErrorCode ?? "#VALUE!");
                return true;
            }
            if (rows > ExcelA1.MaxRows || columns > ExcelA1.MaxColumns) {
                array = ArrayError("#NUM!");
                return true;
            }
            if (!TryGetFormulaRangeCellCount(1, 1, rows, columns, out int count)) return false;
            FormulaArgumentValue padding = default;
            if (count != source.Values.Length && !TryResolveArrayReshapePadding(args, 3, out padding)) return false;
            var values = new FormulaArgumentValue[count];
            for (int row = 0; row < rows; row++) {
                for (int column = 0; column < columns; column++) {
                    values[row * columns + column] = row < source.Rows && column < source.Columns
                        ? NormalizeArrayOutput(source.Values[row * source.Columns + column]) : padding;
                }
            }
            array = new FormulaArrayValue(rows, columns, values);
            return true;
        }

        private bool TryArrayReshapePosition(IReadOnlyList<string> args, int index, int fallback, out int position,
            out FormulaArgumentValue error) {
            position = fallback;
            error = default;
            return index >= args.Count || string.IsNullOrWhiteSpace(args[index])
                || TryGetLookupPositionArgument(args[index], out position, out error, truncateNegativeFractions: true);
        }

        private bool TryResolveArrayReshapePadding(IReadOnlyList<string> args, int index, out FormulaArgumentValue padding) {
            padding = FormulaArgumentValue.Error("#N/A");
            if (index >= args.Count || string.IsNullOrWhiteSpace(args[index])) return true;
            if (!TryResolveFormulaArgument(args[index], out FormulaArgumentValue value) || value.IsUnresolvedFormula) return false;
            padding = NormalizeArrayOutput(value);
            return true;
        }
    }
}
