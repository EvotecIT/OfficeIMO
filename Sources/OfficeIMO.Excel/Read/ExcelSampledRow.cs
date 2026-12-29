namespace OfficeIMO.Excel {
    /// <summary>
    /// The values of one row kept for schema inference. A row that spans many columns and fills few of them keeps only
    /// its filled values, so sampling it costs what it holds instead of what the sheet spans.
    /// </summary>
    internal readonly struct ExcelSampledRow {
        private readonly object[] _values;
        private readonly int[]? _ordinals;
        private readonly int _fieldCount;

        private ExcelSampledRow(object[] values, int[]? ordinals, int fieldCount) {
            _values = values;
            _ordinals = ordinals;
            _fieldCount = fieldCount;
        }

        /// <summary>Keeps <paramref name="values"/> itself, or a copy of its filled values when most of a wide row is blank.</summary>
        internal static ExcelSampledRow Create(object[] values, out bool copied) {
            copied = false;
            if (values.Length < ExcelSparseRowSlots.MinimumFields) return new ExcelSampledRow(values, null, values.Length);
            int filled = 0;
            foreach (object value in values) {
                if (!ReferenceEquals(value, DBNull.Value)) filled++;
            }
            if (filled > values.Length / 2) return new ExcelSampledRow(values, null, values.Length);

            var kept = new object[filled];
            var ordinals = new int[filled];
            int next = 0;
            for (int ordinal = 0; next < filled; ordinal++) {
                if (ReferenceEquals(values[ordinal], DBNull.Value)) continue;
                kept[next] = values[ordinal];
                ordinals[next++] = ordinal;
            }
            copied = true;
            return new ExcelSampledRow(kept, ordinals, values.Length);
        }

        internal bool IsEmpty => _values == null;

        /// <summary>The number of values the row keeps.</summary>
        internal int StoredCount => _values.Length;

        internal object StoredValue(int index) => _values[index];

        internal int StoredOrdinal(int index) => _ordinals == null ? index : _ordinals[index];

        internal object this[int ordinal] {
            get {
                if (_ordinals == null) return _values[ordinal];
                if ((uint)ordinal >= (uint)_fieldCount) throw new IndexOutOfRangeException();
                int index = Array.BinarySearch(_ordinals, ordinal);
                return index < 0 ? DBNull.Value : _values[index];
            }
        }
    }
}
