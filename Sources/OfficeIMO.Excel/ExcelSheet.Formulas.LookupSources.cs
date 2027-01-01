using System.Collections;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // Reference-backed sources resolve only visited cells. In particular a
        // binary lookup must not materialize its entire input or return range.
        // A source reads a value array, a reference window or one value repeated over its whole shape;
        // rows, columns and slices narrow that window without copying it.
        private sealed class FormulaLookupSource : IReadOnlyList<FormulaArgumentValue> {
            private readonly FormulaArgumentValue[]? _values;
            private readonly int _offset;
            private readonly int _stride;
            private readonly ExcelSheet? _owner;
            private readonly ExcelSheet? _sheet;
            private readonly int _top;
            private readonly int _left;
            private readonly bool _constant;
            private readonly int _storedRows;
            // Most sources carry no error, so one is kept boxed rather than widening every source.
            private readonly object? _error;

            private FormulaLookupSource(int rows, int columns, FormulaArgumentValue[]? values, int offset, int stride,
                ExcelSheet? owner, ExcelSheet? sheet, int top, int left, bool constant, FormulaArgumentValue error, int storedRows) {
                Rows = rows;
                Columns = columns;
                _values = values;
                _offset = offset;
                _stride = stride;
                _owner = owner;
                _sheet = sheet;
                _top = top;
                _left = left;
                _constant = constant;
                _storedRows = storedRows;
                _error = error.IsError ? error : null;
            }

            /// <summary>Reads row-major values; <paramref name="stride"/> is the width of the stored rows.</summary>
            internal static FormulaLookupSource FromValues(int rows, int columns, FormulaArgumentValue[] values, int stride,
                FormulaArgumentValue error = default) =>
                new(rows, columns, values, 0, stride, null, null, 0, 0, false, error, values.Length / stride);

            /// <summary>Resolves cells of <paramref name="sheet"/> from <paramref name="top"/>, <paramref name="left"/> as the owner's dependencies.</summary>
            internal static FormulaLookupSource FromReference(ExcelSheet owner, ExcelSheet sheet, int rows, int columns, int top, int left, int storedRows) =>
                new(rows, columns, null, 0, 0, owner, sheet, top, left, false, default, storedRows);

            internal static FormulaLookupSource FromConstant(FormulaArgumentValue value, FormulaArgumentValue error) =>
                new(1, 1, new[] { value }, 0, 0, null, null, 0, 0, true, error, 1);

            internal int Rows { get; }
            internal int Columns { get; }
            /// <summary>The rows that can differ: every later one equals the last of them.</summary>
            internal int StoredRows => _storedRows;
            /// <summary>Whether the source is a range of cells, also when their plain values were read ahead.</summary>
            internal bool IsReference => _sheet != null;
            /// <summary>The cells a reference source stands for.</summary>
            internal FormulaArea Area => new(_sheet!, _top, _left, _top + Rows - 1, _left + Columns - 1);
            internal FormulaArgumentValue Error => _error is FormulaArgumentValue error ? error : default;
            public int Count => Rows * Columns;
            public FormulaArgumentValue this[int index] => At(index / Columns, index % Columns);

            internal FormulaArgumentValue At(int row, int column) {
                if (row >= _storedRows) row = _storedRows - 1;
                if (_values != null) return _values[_constant ? 0 : _offset + row * _stride + column];
                return _owner!.ResolveFormulaDependency(_sheet!, _top + row, _left + column);
            }

            /// <summary>The index of a row or column whose values the pass keeps.</summary>
            internal bool TryGetValueIndex(FormulaCalculationContext context, out FormulaValueIndex index) {
                index = null!;
                return _values != null && !_constant && (Columns == 1 || Rows == 1)
                    && context.TryGetValueIndex(_values, _offset, Columns == 1 ? _stride : 1, _storedRows * Columns, out index);
            }

            internal FormulaLookupSource Column(int column) => Slice(0, column, Rows, 1);
            internal FormulaLookupSource Row(int row) => Slice(row, 0, 1, Columns);
            internal FormulaLookupSource Slice(int row, int column, int rows, int columns) {
                // Blank rows past the stored ones read alike, but a reference keeps the row it stands for.
                if (_owner != null)
                    return new(rows, columns, null, 0, 0, _owner, _sheet, _top + row, _left + column, false, default,
                        Math.Max(1, Math.Min(rows, _storedRows - row)));
                int top = _top + row, left = _left + column;
                if (row >= _storedRows) row = _storedRows - 1;
                int storedRows = Math.Min(rows, _storedRows - row);
                if (_constant) return new(rows, columns, _values, 0, 0, null, null, 0, 0, true, default, 1);
                return new(rows, columns, _values, _offset + row * _stride + column, _stride, null, _sheet, top, left, false, default, storedRows);
            }

            /// <summary>Reads plain cells once for the pass, for lookups that search the same ones; the source still stands for them.</summary>
            internal FormulaLookupSource WithPlainValues() =>
                _owner != null && _owner.TryGetPlainCalculatedRange(_sheet!, _top, _left, _top + _storedRows - 1, _left + Columns - 1,
                    out FormulaArgumentValue[] plain)
                    ? new(Rows, Columns, plain, 0, Columns, null, _sheet, _top, _left, false, default, _storedRows) : this;

            public IEnumerator<FormulaArgumentValue> GetEnumerator() {
                for (int index = 0; index < Count; index++) yield return this[index];
            }
            IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
        }

        private bool TryResolveLookupSource(string token, ref int budget, out FormulaLookupSource source,
            bool preserveScalarValue = false, int arrayDepth = 0) {
            source = null!;
            if (TryResolveFormulaRangeReferenceWithError(token, out ExcelSheet sheet,
                out int r1, out int c1, out int r2, out int c2, out FormulaArgumentValue referenceError)) {
                // Lookups read only the cells they visit, so a reference of any size leaves the budget to arrays.
                if (!TryCreateReferenceSource(sheet, r1, c1, r2, c2, out source)) return false;
                if ((long)source.StoredRows * source.Columns <= MaxFormulaArrayCells) source = source.WithPlainValues();
                return true;
            }
            if (referenceError.IsError) {
                source = FormulaLookupSource.FromConstant(referenceError, referenceError);
                return true;
            }
            if (!TryEvaluateArrayValue(token, arrayDepth, out FormulaArrayValue array, preserveScalarValue)
                || array.StoredValues.Length > budget) return false;
            budget -= array.StoredValues.Length;
            FormulaArgumentValue error = array.Length == 1 && array.First.IsError
                && !token.TrimStart().StartsWith("{", StringComparison.Ordinal) ? array.First : default;
            source = FormulaLookupSource.FromValues(array.Rows, array.Columns, array.StoredValues, array.Columns, error);
            return true;
        }

        private bool TryCreateReferenceSource(ExcelSheet sheet, int r1, int c1, int r2, int c2, out FormulaLookupSource source) {
            source = null!;
            int rows = r2 - r1 + 1, columns = c2 - c1 + 1;
            if (rows <= 0 || columns <= 0 || (long)rows * columns > int.MaxValue) return false;
            source = FormulaLookupSource.FromReference(this, sheet, rows, columns, r1, c1,
                GetStoredRangeBottom(sheet, r1, c1, r2, c2) - r1 + 1);
            return true;
        }

        /// <summary>
        /// Returns a lookup range of plain values read once for the pass. Reading such a range ahead evaluates nothing
        /// and charges no dependency depth, so it matches the lazy read; ranges with formulas or array output stay lazy.
        /// </summary>
        private bool TryGetPlainCalculatedRange(ExcelSheet sheet, int r1, int c1, int r2, int c2, out FormulaArgumentValue[] values) {
            values = null!;
            NoteLinkedRead(sheet);
            if (_formulaCalculationContext is not { IsDisposed: false } context || _formulaEvaluationCache == null) return false;
            var key = (sheet.FormulaSheetKey, r1, c1, r2, c2);
            if (context.Ranges.TryGetValue(key, out var range)) {
                if (range.Depth != 0) return false;
                values = range.Values;
                return true;
            }
            if (context.LazyRanges.Contains(key)) return false;
            if (((long)r2 - r1 + 1) * ((long)c2 - c1 + 1) > MaxResolvedFormulaRangeCells
                || _excelDocument.HasCellMetadataPart
                || sheet._formulaEvaluationCache == null
                || sheet.GetFixedArraySheetIndex().Owners.Count != 0) {
                context.LazyRanges.Add(key);
                return false;
            }

            var resolved = new FormulaArgumentValue[(r2 - r1 + 1) * (c2 - c1 + 1)];
            int index = 0;
            for (int row = r1; row <= r2; row++) {
                for (int column = c1; column <= c2; column++) {
                    if (sheet.HasFormulaCell(row, column)) {
                        context.LazyRanges.Add(key);
                        return false;
                    }
                    FormulaArgumentValue value = sheet.ResolveCellArgument(row, column);
                    if (value.IsUnresolvedFormula || value.IsUnevaluatedFormulaCache) {
                        context.LazyRanges.Add(key);
                        return false;
                    }
                    resolved[index++] = value;
                }
            }
            if (!context.RememberRange(key, resolved, 0)) context.LazyRanges.Add(key);
            values = resolved;
            return true;
        }

        private static FormulaLookupSource LookupScalarSource(FormulaArgumentValue value) =>
            FormulaLookupSource.FromConstant(value, value.IsError ? value : default);

        private static bool TryMaterializeLookupArray(FormulaLookupSource source, out FormulaArrayValue array) {
            array = null!;
            if (source.Count > MaxResolvedFormulaRangeCells) return false;
            var values = new FormulaArgumentValue[source.StoredRows * source.Columns];
            for (int index = 0; index < values.Length; index++) {
                // Range consumers retain empty references; output-cell publication applies zero coercion.
                values[index] = source[index];
                if (values[index].IsUnresolvedFormula) return false;
            }
            array = new FormulaArrayValue(source.Rows, source.Columns, values, isScalarArgument: source.Count == 1);
            return true;
        }

        private static bool LookupValuesEqual(FormulaArgumentValue left, FormulaArgumentValue right) {
            if (left.IsError || right.IsError || left.IsUnresolvedFormula || right.IsUnresolvedFormula) return false;
            if (left.HasValue != right.HasValue || left.IsBoolean != right.IsBoolean || left.Number.HasValue != right.Number.HasValue) return false;
            if (left.Number.HasValue) return left.Number.Value == right.Number!.Value;
            return string.Equals(left.Text ?? string.Empty, right.Text ?? string.Empty, StringComparison.OrdinalIgnoreCase);
        }
    }
}
