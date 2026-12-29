using System.Runtime.InteropServices;

namespace OfficeIMO.Excel.Xlsb.Read {
    internal sealed partial class XlsbTabularDataReader {
        private readonly Type[] _columnTypes;
        private readonly List<XlsbBufferedRow>? _schemaRows;
        private int _schemaRowIndex;

        private List<XlsbBufferedRow> BufferSchemaRows() {
            if (_options.MaxDataReaderSchemaSampleRows < 0) {
                throw new ArgumentOutOfRangeException(
                    nameof(_options.MaxDataReaderSchemaSampleRows),
                    "Schema sample row limit cannot be negative.");
            }
            if (_options.SchemaSampleRows > _options.MaxDataReaderSchemaSampleRows) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxDataReaderSchemaSampleRows", _options.MaxDataReaderSchemaSampleRows, message: $"Schema sample row count exceeds {_options.MaxDataReaderSchemaSampleRows}.");
            }
            if (_options.MaxDataReaderBufferedCells <= 0L) {
                throw new ArgumentOutOfRangeException(
                    nameof(_options.MaxDataReaderBufferedCells),
                    "Buffered cell limit must be greater than zero.");
            }

            var rows = new List<XlsbBufferedRow>(Math.Min(_options.SchemaSampleRows, 256));
            var inferred = new Type?[FieldCount];
            var mixed = new bool[FieldCount];
            long bufferedCells = 0;
            while (rows.Count < _options.SchemaSampleRows) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (!ReadSourceRow()) {
                    break;
                }

                XlsbBufferedRow? sparseRow = UsesSparseRows ? CaptureFilledCells() : null;
                bufferedCells += sparseRow?.HeldCells ?? FieldCount;
                if (bufferedCells > _options.MaxDataReaderBufferedCells) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxDataReaderBufferedCells", _options.MaxDataReaderBufferedCells, message: $"Schema sampling would buffer {bufferedCells} cells, exceeding the configured limit of {_options.MaxDataReaderBufferedCells}.");
                }

                rows.Add(sparseRow ?? new XlsbBufferedRow(
                    null,
                    (XlsbTabularValueKind[])_kinds.Clone(),
                    (double[])_numbers.Clone(),
                    (bool[])_booleans.Clone(),
                    (string?[])_strings.Clone(),
                    (object?[])_customValues.Clone(),
                    _storedValues == null ? null : (bool[])_storedValues.Clone(),
                    null));
                for (int ordinal = NextFilledOrdinal(0); ordinal >= 0; ordinal = NextFilledOrdinal(ordinal + 1)) {
                    if (mixed[ordinal]
                        || _kinds[ordinal] == XlsbTabularValueKind.Custom
                        && IsMissingCustomValue(_customValues[ordinal])) {
                        continue;
                    }

                    Type next = GetValueType(ordinal);
                    if (inferred[ordinal] == null) {
                        inferred[ordinal] = next;
                    } else if (inferred[ordinal] != next) {
                        inferred[ordinal] = typeof(object);
                        mixed[ordinal] = true;
                    }
                }
            }

            for (int ordinal = 0; ordinal < FieldCount; ordinal++) {
                _columnTypes[ordinal] = inferred[ordinal] ?? typeof(object);
            }

            _hasCurrentRow = false;
            Array.Clear(_kinds, 0, _kinds.Length);
            Array.Clear(_strings, 0, _strings.Length);
            Array.Clear(_customValues, 0, _customValues.Length);
            ResetUtf8TextState();
            return rows;
        }

        /// <summary>Copies the current row's filled cells, and which cells the sheet stores when a converter can change that.</summary>
        private XlsbBufferedRow CaptureFilledCells() {
            int[] ordinals = ListFilled(MemoryMarshal.AsBytes(_kinds.AsSpan()));
            var row = new XlsbBufferedRow(ordinals, new XlsbTabularValueKind[ordinals.Length], new double[ordinals.Length],
                new bool[ordinals.Length], new string?[ordinals.Length], new object?[ordinals.Length], null,
                _storedValues == null ? null : ListFilled(MemoryMarshal.AsBytes(_storedValues.AsSpan())));
            for (int index = 0; index < ordinals.Length; index++) {
                int ordinal = ordinals[index];
                row.Kinds[index] = _kinds[ordinal];
                row.Numbers[index] = _numbers[ordinal];
                row.Booleans[index] = _booleans[ordinal];
                row.Strings[index] = _strings[ordinal];
                row.CustomValues[index] = _customValues[ordinal];
            }
            return row;
        }

        private static int[] ListFilled(ReadOnlySpan<byte> slots) {
            var filled = new List<int>();
            for (int slot = ExcelSparseRowSlots.NextFilled(slots, 0); slot >= 0; slot = ExcelSparseRowSlots.NextFilled(slots, slot + 1)) {
                filled.Add(slot);
            }
            return filled.ToArray();
        }

        private void LoadFilledCells(XlsbBufferedRow row, int[] ordinals) {
            ResetRowState();
            for (int index = 0; index < ordinals.Length; index++) {
                int ordinal = ordinals[index];
                _kinds[ordinal] = row.Kinds[index];
                _numbers[ordinal] = row.Numbers[index];
                _booleans[ordinal] = row.Booleans[index];
                _strings[ordinal] = row.Strings[index];
                _customValues[ordinal] = row.CustomValues[index];
            }
            if (row.StoredOrdinals != null) {
                _storedValues.AsSpan().Clear();
                foreach (int ordinal in row.StoredOrdinals) _storedValues![ordinal] = true;
            }
        }

        private void LoadBufferedRow(XlsbBufferedRow row) {
            if (row.Ordinals != null) {
                LoadFilledCells(row, row.Ordinals);
                return;
            }
            ResetUtf8TextState();
            Array.Copy(row.Kinds, _kinds, FieldCount);
            Array.Copy(row.Numbers, _numbers, FieldCount);
            Array.Copy(row.Booleans, _booleans, FieldCount);
            Array.Copy(row.Strings, _strings, FieldCount);
            Array.Copy(row.CustomValues, _customValues, FieldCount);
            if (row.StoredValues != null) Array.Copy(row.StoredValues, _storedValues!, FieldCount);
        }

        private static Type[] CreateObjectColumnTypes(int fieldCount) {
            var types = new Type[fieldCount];
            for (int ordinal = 0; ordinal < types.Length; ordinal++) {
                types[ordinal] = typeof(object);
            }

            return types;
        }

        private sealed class XlsbBufferedRow {
            internal XlsbBufferedRow(
                int[]? ordinals,
                XlsbTabularValueKind[] kinds,
                double[] numbers,
                bool[] booleans,
                string?[] strings,
                object?[] customValues,
                bool[]? storedValues,
                int[]? storedOrdinals) {
                Ordinals = ordinals;
                StoredOrdinals = storedOrdinals;
                Kinds = kinds;
                Numbers = numbers;
                Booleans = booleans;
                Strings = strings;
                CustomValues = customValues;
                StoredValues = storedValues;
            }

            /// <summary>The columns of the kept cells, or null when every column is kept.</summary>
            internal int[]? Ordinals { get; }

            internal int[]? StoredOrdinals { get; }

            internal int HeldCells => Math.Max(1, Math.Max(Kinds.Length, StoredOrdinals?.Length ?? 0));

            internal XlsbTabularValueKind[] Kinds { get; }

            internal double[] Numbers { get; }

            internal bool[] Booleans { get; }

            internal string?[] Strings { get; }

            internal object?[] CustomValues { get; }

            internal bool[]? StoredValues { get; }
        }
    }
}
