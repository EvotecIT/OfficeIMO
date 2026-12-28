namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// The rows of a kept range, or of one row or column in it, by value, for conditional aggregates and exact lookups
        /// that search the same cells again and again.
        /// It is built on the second search, because a range searched once is cheaper to read through.
        /// </summary>
        internal sealed class FormulaValueIndex {
            private readonly FormulaArgumentValue[] _values;
            private readonly int _offset, _stride, _count;
            private bool _searched;
            // Each value leads to its first row, and each row to the next one with that value.
            private Dictionary<double, (int First, int Count)>? _numbers;
            private Dictionary<string, (int First, int Count)>? _texts;
            private int[]? _nextNumber, _nextText;

            internal FormulaValueIndex(FormulaArgumentValue[] values) : this(values, 0, 1, values.Length) { }

            internal FormulaValueIndex(FormulaArgumentValue[] values, int offset, int stride, int count) {
                _values = values;
                _offset = offset;
                _stride = stride;
                _count = count;
            }

            private bool IsReady() {
                if (_count < 32) return false;
                if (!_searched) {
                    _searched = true;
                    return false;
                }
                if (_numbers == null) Build();
                return true;
            }

            /// <summary>
            /// Finds the first row an exact lookup of a number or text matches, or -1; returns false when the range is to
            /// be read through instead.
            /// </summary>
            internal bool TryFindFirst(FormulaArgumentValue value, out int row) {
                row = -1;
                if (value.IsBoolean || value.IsError || !value.HasValue || !IsReady()) return false;
                int[] next;
                (int First, int Count) found;
                if (value.Number.HasValue) {
                    next = _nextNumber!;
                    if (!_numbers!.TryGetValue(value.Number.Value, out found)) return true;
                } else {
                    next = _nextText!;
                    if (!_texts!.TryGetValue(value.Text ?? string.Empty, out found)) return true;
                }
                for (int candidate = found.First; candidate >= 0; candidate = next[candidate]) {
                    if (!LookupValuesEqual(_values[_offset + candidate * _stride], value)) continue;
                    row = candidate;
                    break;
                }
                return true;
            }

            /// <summary>Finds every row that can equal a criterion; the criterion itself decides which of them do.</summary>
            internal bool TryFind(double? number, string text, out FormulaCandidateRows rows) {
                rows = default;
                if (!IsReady()) return false;
                (int First, int Count) numbers = (-1, 0), texts;
                if (number.HasValue && !_numbers!.TryGetValue(number.Value, out numbers)) numbers = (-1, 0);
                if (!_texts!.TryGetValue(text, out texts)) texts = (-1, 0);
                rows = new FormulaCandidateRows(numbers.First, _nextNumber!, texts.First, _nextText!, numbers.Count + texts.Count);
                return true;
            }

            private void Build() {
                _numbers = new Dictionary<double, (int, int)>();
                _texts = new Dictionary<string, (int, int)>(StringComparer.OrdinalIgnoreCase);
                _nextNumber = new int[_count];
                _nextText = new int[_count];
                // Going backwards leaves each chain in row order, the order sums add in.
                for (int row = _count - 1; row >= 0; row--) {
                    ref readonly FormulaArgumentValue value = ref _values[_offset + row * _stride];
                    // An error or logical value never equals a number or text.
                    if (value.IsError || value.IsBoolean) continue;
                    if (value.Number.HasValue) Link(_numbers, value.Number.Value, _nextNumber, row);
                    // A criterion that reads as a number is compared as one, so a number's own spelling is not needed.
                    if (!value.IsTextNumberSpelling) Link(_texts, value.Text ?? string.Empty, _nextText, row);
                }
            }

            private static void Link<TKey>(Dictionary<TKey, (int First, int Count)> rows, TKey key, int[] next, int row) where TKey : notnull {
                bool known = rows.TryGetValue(key, out (int First, int Count) found);
                next[row] = known ? found.First : -1;
                rows[key] = (row, found.Count + 1);
            }
        }

        /// <summary>The rows a conditional aggregate has to test, in order: all of them, or those an index found.</summary>
        internal struct FormulaCandidateRows {
            private readonly int[]? _nextNumber, _nextText;
            private int _number, _text;

            /// <summary>Every row below <paramref name="count"/>.</summary>
            internal FormulaCandidateRows(int count) {
                _nextNumber = _nextText = null;
                _number = _text = -1;
                Count = count;
                Current = -1;
            }

            internal FormulaCandidateRows(int number, int[] nextNumber, int text, int[] nextText, int count) {
                _nextNumber = nextNumber;
                _nextText = nextText;
                _number = number;
                _text = text;
                Count = count;
                Current = -1;
            }

            internal int Count { get; }
            internal int Current { get; private set; }

            internal bool MoveNext() {
                if (_nextNumber == null) return ++Current < Count;
                if (_number < 0 && _text < 0) return false;
                Current = _text < 0 || _number >= 0 && _number < _text ? _number : _text;
                // A number stored with its own text can be in both chains.
                if (_number == Current) _number = _nextNumber[Current];
                if (_text == Current) _text = _nextText![Current];
                return true;
            }
        }

        private bool TryGetValueIndex(IReadOnlyList<FormulaArgumentValue> stored, out FormulaValueIndex index) {
            index = null!;
            return stored is FormulaArgumentValue[] values && _formulaCalculationContext is { IsDisposed: false } context
                && context.TryGetValueIndex(values, out index);
        }

        /// <summary>
        /// Narrows the rows to test to those an equality criterion can match, using the most selective one. Other
        /// criteria (comparisons, wildcards, logical values and errors) read every row.
        /// </summary>
        private FormulaCandidateRows FindCandidateRows((IReadOnlyList<FormulaArgumentValue> Values, FormulaCriteria Criteria)[] sets, int count) {
            var rows = new FormulaCandidateRows(count);
            foreach ((IReadOnlyList<FormulaArgumentValue> values, FormulaCriteria criteria) in sets) {
                if (criteria.Kind != FormulaCriteriaOperator.Equal || criteria.IsTextPattern || criteria.Logical.HasValue || criteria.ErrorCode != null) continue;
                IReadOnlyList<FormulaArgumentValue> stored = GetStoredValues(values);
                // The index has to cover every visited row, which a range with fewer stored rows than another does not.
                if (stored.Count == count && TryGetValueIndex(stored, out FormulaValueIndex index)
                    && index.TryFind(criteria.Number, criteria.Text, out FormulaCandidateRows found) && found.Count < rows.Count) rows = found;
            }
            return rows;
        }
    }
}
