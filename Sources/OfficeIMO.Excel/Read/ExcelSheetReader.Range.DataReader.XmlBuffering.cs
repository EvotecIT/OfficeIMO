using System.Runtime.InteropServices;
using System.Xml;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        private sealed partial class ExcelXmlRangeDataReader {
            private void CompleteCurrentXmlRow() {
                if (!_currentRowActive || _currentRowFinished) return;

                // Complete the character-bounded row before exposing any scalar:
                // duplicate or descending cells must agree with bulk getters.
                ThrowIfReadCancellationRequested();
                while (_reader.Read()) {
                    ThrowIfReadCancellationRequested();
                    if (_reader.NodeType == XmlNodeType.EndElement && _reader.Depth == _currentRowDepth && _reader.LocalName == "row") {
                        _currentRowActive = false;
                        _currentRowFinished = true;
                        break;
                    }
                    if (!SpreadsheetXmlContent.IsDirectChildElement(_reader, _currentRowDepth, "c")) continue;

                    int columnIndex = GetXmlCellColumnIndex(_reader, ref _currentNextCellColumnIndex);
                    if (columnIndex < _firstColumn || columnIndex > _lastColumn) {
                        SkipXmlElement(_reader, "c");
                        continue;
                    }
                    int ordinal = columnIndex - _firstColumn;
                    if ((uint)ordinal >= (uint)_fieldCount) {
                        SkipXmlElement(_reader, "c");
                        continue;
                    }

                    if (_currentCellPresence != null) _currentCellPresence[ordinal] = true;
                    _currentValues[ordinal] = ReadBoundedXmlCellValue(_currentCellPresence, ordinal);
                    _currentPrimitiveKinds[ordinal] = XmlDataReaderPrimitiveKind.None;
                    _currentValueLoaded[ordinal] = true;
                }
            }

            /// <summary>A cell of a row that was stored out of order. A later one for the same column replaces it.</summary>
            private readonly struct BufferedCell {
                internal BufferedCell(int ordinal, object? value, bool isPresent) {
                    Ordinal = ordinal;
                    Value = value;
                    IsPresent = isPresent;
                }

                internal int Ordinal { get; }

                internal object? Value { get; }

                internal bool IsPresent { get; }
            }

            private void LoadBufferedCells(List<BufferedCell> cells) {
                if (_currentCellPresence != null) Array.Clear(_currentCellPresence, 0, _currentCellPresence.Length);
                foreach (BufferedCell cell in cells) {
                    _currentValues[cell.Ordinal] = cell.Value;
                    _currentPrimitiveKinds[cell.Ordinal] = XmlDataReaderPrimitiveKind.None;
                    _currentValueLoaded[cell.Ordinal] = true;
                    if (_currentCellPresence != null) _currentCellPresence[cell.Ordinal] = cell.IsPresent;
                }
            }

            private void ReadBufferedXmlRowCells(List<BufferedCell> cells, bool countsCells) {
                if (_reader.IsEmptyElement) return;
                int depth = _reader.Depth;
                int nextColumn = 1;
                while (_reader.Read()) {
                    ThrowIfReadCancellationRequested();
                    if (_reader.NodeType == XmlNodeType.EndElement && _reader.Depth == depth && _reader.LocalName == "row") return;
                    if (!SpreadsheetXmlContent.IsDirectChildElement(_reader, depth, "c")) continue;

                    int columnIndex = GetXmlCellColumnIndex(_reader, ref nextColumn);
                    if (columnIndex < _firstColumn || columnIndex > _lastColumn) {
                        SkipXmlElement(_reader, "c");
                        continue;
                    }
                    int ordinal = columnIndex - _firstColumn;
                    if ((uint)ordinal >= (uint)_fieldCount) {
                        SkipXmlElement(_reader, "c");
                        continue;
                    }

                    // A narrow row was counted by its width, so only cells repeated beyond that add to it.
                    if (countsCells || cells.Count >= _fieldCount) CountBufferedCells(1);
                    if (_currentCellPresence != null) _currentCellPresence[ordinal] = true;
                    object? value = ReadBoundedXmlCellValue(_currentCellPresence, ordinal);
                    cells.Add(new BufferedCell(ordinal, value, _currentCellPresence == null || _currentCellPresence[ordinal]));
                }
            }

            private object? ReadBoundedXmlCellValue(bool[]? presence, int ordinal) {
                try {
                    return _owner.ReadXmlCellValue(_reader, ReadXmlCellTypeAttribute(_reader),
                        preserveDateSerial: true, textBudget: _xmlTextBudget!,
                        storedValues: _trackStoredValues ? presence : null, ordinal: ordinal);
                } catch (OfficeLimitExceededException) when (_xmlTextBudget!.WasExceeded) {
                    _xmlTextBufferingFailed = true;
                    ReleaseCurrentValueReferences();
                    ReleaseBufferedValueReferences();
                    _currentRow = null;
                    _currentCellPresence = null;
                    _currentRowActive = false;
                    _currentRowFinished = true;
                    ReleaseXmlReader();
                    _stream.Dispose();
                    throw;
                }
            }

            private void ThrowIfXmlTextBufferingFailed() {
                if (_xmlTextBufferingFailed) {
                    throw ExcelReadLimitFailure.Create(nameof(ExcelReaderOptions.MaxXmlDataReaderBufferedCharacters), _xmlTextBudget!.MaxCharacters,
                        $"The XML range data reader exceeded {nameof(ExcelReaderOptions.MaxXmlDataReaderBufferedCharacters)}. Close the reader.");
                }
            }

            private void ReleaseCurrentValueReferences() {
                // A blank row never holds values and the slots were cleared when it became current. One stray cell in the
                // last column would otherwise clear 16,384 slots for each of a million blank rows.
                if (ReferenceEquals(_currentRow, _blankRow)) return;
                if (_fieldCount >= ExcelSparseRowSlots.MinimumFields
                    && (_currentRow == null || ReferenceEquals(_currentRow, _currentValues)) && !_hasUnmarkedValue) {
                    ReleaseLoadedValues(MemoryMarshal.AsBytes(_currentValueLoaded.AsSpan()));
                    ReleaseLoadedValues(MemoryMarshal.AsBytes(_currentPrimitiveKinds.AsSpan()));
                    return;
                }
                _hasUnmarkedValue = false;
                if (_currentRow != null && !ReferenceEquals(_currentRow, _currentValues)) {
                    _currentRow.AsSpan().Clear();
                }
                _currentValues.AsSpan().Clear();
                _currentValueLoaded.AsSpan().Clear();
                _currentPrimitiveKinds.AsSpan().Clear();
            }

            // Reading a value marks its slot as loaded or gives it a primitive kind.
            private void ReleaseLoadedValues(ReadOnlySpan<byte> marks) {
                for (int ordinal = ExcelSparseRowSlots.NextFilled(marks, 0); ordinal >= 0; ordinal = ExcelSparseRowSlots.NextFilled(marks, ordinal + 1)) {
                    _currentValues[ordinal] = null;
                    _currentValueLoaded[ordinal] = false;
                    _currentPrimitiveKinds[ordinal] = XmlDataReaderPrimitiveKind.None;
                }
            }

            private void ReleaseBufferedValueReferences() {
                _bufferedRows?.Clear();
            }

            private void ReleaseXmlReader() {
                // The stream is only opened for the XML path; even a null check of the reader would load System.Xml.
                if (!ReferenceEquals(_stream, Stream.Null)) DisposeXmlReader();
            }

            private void DisposeXmlReader() {
                // Disposing XmlReader alone can retain its CDATA strings and
                // builder storage. Failed/closed readers must drop that root.
                XmlReader? reader = _reader;
                _reader = null!;
                reader?.Dispose();
            }
        }
    }
}
