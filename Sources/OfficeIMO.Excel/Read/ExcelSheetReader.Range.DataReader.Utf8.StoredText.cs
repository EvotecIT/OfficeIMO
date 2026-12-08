using System.Buffers;
using System.Text;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        private sealed partial class ExcelUtf8RangeRowSource {
            private const int MaximumStoredTextCacheSlots = 64 * 1024;
            private const int MaximumStoredTextSlotsPerColumn = 1024;
            private const int MinimumStoredTextSlotsPerColumn = 64;
            private const int MaximumCachedStoredTextBytes = 32;
            private const int StoredTextSampleSize = 2048;
            private string?[]? _storedTextCache;
            private int[]? _storedTextColumnSamples;
            private int _storedTextSlotsPerColumn;

            /// <summary>
            /// Returns the cell's text as the worksheet stores it: shared-string text, inline text, or the raw
            /// value text of numbers, dates, booleans, errors and cached formula results. Text the index did not
            /// isolate, such as rich inline runs, returns false so the caller can use the converted value.
            /// </summary>
            internal bool TryGetStoredText(int ordinal, out string value) {
                EnsureNotDisposed();
                value = string.Empty;
                int cellIndex = _currentRowOffset + ordinal;
                Utf8CellKind kind = (Utf8CellKind)(_cellKinds![cellIndex] & CellKindMask);
                if (kind == Utf8CellKind.Missing) return true;

                int start = _valueStarts![cellIndex];
                int length = _valueLengths![cellIndex];
                if (kind == Utf8CellKind.SharedString) {
                    // A formula without a cached result stores nothing, as for the other cell kinds.
                    if (length < 0 && length != SharedStringIndexValueLength && _formulaLengths != null && _formulaLengths[cellIndex] >= 0) {
                        return true;
                    }
                    int index = start;
                    if (length != SharedStringIndexValueLength
                        && (length < 0 || !TryParseInt32(_buffer.AsSpan(start, length), out index))) {
                        return false;
                    }

                    string? sharedText = _owner.GetSharedString(index);
                    if (sharedText == null) return false;
                    value = sharedText;
                    return true;
                }

                bool text = kind == Utf8CellKind.String || kind == Utf8CellKind.InlineString;
                if (length < 0) {
                    // A value cell without <v> stores nothing; text the index could not isolate needs the full read.
                    return !text || _formulaLengths != null && _formulaLengths[cellIndex] >= 0;
                }

                value = text
                    ? Utilities.ExcelSanitizer.DecodeXString(DecodeString(start, length))
                    : DecodeStoredValue(ordinal, start, length);
                return true;
            }

            /// <summary>
            /// Decodes a number, date, boolean or error value. Columns repeat such values (dates, codes, small
            /// counts), so each column keeps a small table of recent text and returns the same string for the same
            /// bytes. A column whose values rarely repeat stops using its table.
            /// </summary>
            private string DecodeStoredValue(int column, int start, int length) {
                if (length == 0) return string.Empty;
                if (length > MaximumCachedStoredTextBytes || (uint)column >= (uint)_fieldCount) {
                    return DecodeString(start, length);
                }

                ReadOnlySpan<byte> bytes = _buffer.AsSpan(start, length);
                uint hash = 2166136261;
                for (int index = 0; index < bytes.Length; index++) {
                    byte current = bytes[index];
                    // Entities, line breaks and non-ASCII text keep the XML text decoding.
                    if (current >= 0x80 || current == (byte)'&' || current == (byte)'\r') return DecodeString(start, length);
                    hash = (hash ^ current) * 16777619;
                }

                int[] samples = _storedTextColumnSamples ??= RentStoredTextSamples();
                ref int lookups = ref samples[column * 2];
                if (lookups < 0) return CreateAsciiString(bytes);

                string?[] cache = _storedTextCache ??= RentStoredTextCache();
                ref string? slot = ref cache[column * _storedTextSlotsPerColumn + (int)(hash & (uint)(_storedTextSlotsPerColumn - 1))];
                ref int hits = ref samples[column * 2 + 1];
                string? cached = slot;
                string value;
                if (cached != null && AsciiEquals(cached, bytes)) {
                    hits++;
                    value = cached;
                } else {
                    value = CreateAsciiString(bytes);
                    slot = value;
                }

                if (++lookups == StoredTextSampleSize) {
                    lookups = hits < StoredTextSampleSize / 16 ? -1 : 0;
                    hits = 0;
                }

                return value;
            }

            private static string CreateAsciiString(ReadOnlySpan<byte> bytes) {
#if NET8_0_OR_GREATER
                return Encoding.ASCII.GetString(bytes);
#else
                var characters = new char[bytes.Length];
                for (int index = 0; index < bytes.Length; index++) characters[index] = (char)bytes[index];
                return new string(characters);
#endif
            }

            private static bool AsciiEquals(string value, ReadOnlySpan<byte> bytes) {
                if (value.Length != bytes.Length) return false;
                for (int index = 0; index < bytes.Length; index++) {
                    if (value[index] != bytes[index]) return false;
                }

                return true;
            }

            private int[] RentStoredTextSamples() {
                int[] samples = ArrayPool<int>.Shared.Rent(_fieldCount * 2);
                Array.Clear(samples, 0, _fieldCount * 2);
                return samples;
            }

            private string?[] RentStoredTextCache() {
                int slots = MaximumStoredTextSlotsPerColumn;
                while (slots > MinimumStoredTextSlotsPerColumn && (long)slots * _fieldCount > MaximumStoredTextCacheSlots) {
                    slots >>= 1;
                }

                _storedTextSlotsPerColumn = slots;
                string?[] cache = ArrayPool<string?>.Shared.Rent(slots * _fieldCount);
                Array.Clear(cache, 0, slots * _fieldCount);
                return cache;
            }

            private void ReturnStoredTextCache() {
                if (_storedTextCache != null) {
                    ArrayPool<string?>.Shared.Return(_storedTextCache, clearArray: true);
                    _storedTextCache = null;
                }

                if (_storedTextColumnSamples != null) {
                    ArrayPool<int>.Shared.Return(_storedTextColumnSamples);
                    _storedTextColumnSamples = null;
                }
            }
        }
    }
}
