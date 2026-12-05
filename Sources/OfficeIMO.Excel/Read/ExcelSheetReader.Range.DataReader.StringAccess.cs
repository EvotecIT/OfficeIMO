using System.Globalization;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        private sealed partial class ExcelXmlRangeDataReader : IExcelStoredTextSource {
            /// <summary>
            /// Loads qualified indexed text into the ordinary current-value cache
            /// without dispatching through numeric, date, or formula conversions.
            /// Unloaded text has no primitive marker; row advancement already clears it.
            /// </summary>
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            private bool TryGetUnloadedString(int ordinal, out string value) {
                EnsureOpenRow();
                if ((uint)ordinal >= (uint)_fieldCount) {
                    throw new IndexOutOfRangeException(ordinal.ToString(CultureInfo.InvariantCulture));
                }

                value = string.Empty;
                if (_utf8Source == null || _currentRowIsBlank || _currentRow == null) return false;
                ref bool loaded = ref _currentValueLoaded[ordinal];
                if (loaded || _owner._opt.CellValueConverter != null
                    || !_utf8Source.TryGetString(ordinal + _utf8SourceOrdinalOffset, out value)) {
                    return false;
                }

                GetValidatedOrdinalSlot(_currentValues, ordinal) = value;
                loaded = true;
                return true;
            }

            /// <inheritdoc />
            public string GetStoredText(int ordinal) {
                EnsureOpenRow();
                if ((uint)ordinal >= (uint)_fieldCount) {
                    throw new IndexOutOfRangeException(ordinal.ToString(CultureInfo.InvariantCulture));
                }

                ThrowIfXmlTextBufferingFailed();
                if (_currentRowIsBlank || _currentRow == null) return string.Empty;
                if (_utf8Source != null && IsCurrentStreamingRow
                    && _utf8Source.TryGetStoredText(ordinal + _utf8SourceOrdinalOffset, out string stored)) {
                    return stored;
                }

                EnsureCurrentValue(ordinal);
                if (IsCurrentStreamingRow && IsCurrentDateSerial(ordinal)) {
                    return ExcelStoredText.FromNumber(_currentDoubleValues[ordinal]);
                }

                object? value = MaterializeCurrentValue(ordinal);
                return value is ExcelDataReaderDateSerial dateSerial
                    ? ExcelStoredText.FromNumber(dateSerial.Serial)
                    : ExcelStoredText.FromValue(value, _owner._dateSystem);
            }
        }

        private sealed partial class ExcelUtf8RangeRowSource {
            /// <summary>
            /// Reads only qualified text cells using the existing XML normalization
            /// and shared-string decoding. Other cell kinds retain value dispatch.
            /// </summary>
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            internal bool TryGetString(int ordinal, out string value) {
                EnsureNotDisposed();
                value = string.Empty;
                int cellIndex = _currentRowOffset + ordinal;
                Utf8CellKind kind = (Utf8CellKind)(_cellKinds![cellIndex] & CellKindMask);
                if ((kind != Utf8CellKind.String && kind != Utf8CellKind.InlineString
                    && kind != Utf8CellKind.SharedString)
                    || _formulaLengths != null && _formulaLengths[cellIndex] >= 0) {
                    return false;
                }

                int length = _valueLengths![cellIndex];
                if (kind == Utf8CellKind.SharedString) {
                    if (length != SharedStringIndexValueLength) return false;
                    string? sharedText = _owner.GetSharedString(_valueStarts![cellIndex]);
                    if (sharedText == null) return false;
                    value = sharedText;
                    return true;
                }

                if (length < 0) return false;
                value = Utilities.ExcelSanitizer.DecodeXString(DecodeString(_valueStarts![cellIndex], length));
                return true;
            }
        }
    }
}
