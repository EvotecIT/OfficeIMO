using System.Globalization;
using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using System.Text;
using System.ComponentModel;
using System.Linq.Expressions;
using System.Runtime.Serialization;
using System.Collections.Concurrent;
using System.Xml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Object-mapping readers for <see cref="ExcelSheetReader"/>.
    /// </summary>
    internal sealed partial class ExcelSheetReader {
        /// <summary>
        /// Streams a rectangular range and maps each data row into an instance of T without materializing the full result set first.
        /// Header cells are matched to public writable properties on T by name (case-insensitive).
        /// Enumerate the returned sequence while the owning reader is still open.
        /// </summary>
        public IEnumerable<T> ReadObjectsStream<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string a1Range, CancellationToken ct = default) where T : new() {
            var (r1, c1, r2, c2) = ExcelA1.ParseRange(a1Range);
            if (r1 > r2 || c1 > c2) throw new ArgumentException($"Invalid range '{a1Range}'.");

            int rows = r2 - r1 + 1;
            int cols = c2 - c1 + 1;
            if (rows <= 1 || cols == 0) {
                return Array.Empty<T>();
            }

            if (CanUseTypedObjectXmlReader()) {
                if (_opt.CellValueConverter == null
                    && _opt.TypeConverter == null) {
                    return ReadObjectsStreamUtf8OrXmlAdaptive<T>(a1Range, r1, c1, r2, c2, cols, ct);
                }

                if (RowsAreSortedWithinRangeXmlFast(r1, r2, ct)) {
                    return ReadObjectsStreamXmlFast<T>(a1Range, r1, c1, r2, c2, cols, ct);
                }

                return ReadObjectsStreamBufferedIterator<T>(a1Range, r1, c1, r2, c2, cols, ct);
            }

            return RowsAreSortedWithinRange(r1, r2, ct)
                ? ReadObjectsStreamIterator<T>(a1Range, r1, c1, r2, c2, cols, ct)
                : ReadObjectsStreamBufferedIterator<T>(a1Range, r1, c1, r2, c2, cols, ct);
        }

        private bool CanUseTypedObjectXmlReader() {
            return CanStreamWorksheetPart();
        }

        private IEnumerable<T> ReadObjectsStreamXmlAdaptive<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
            string a1Range,
            int r1,
            int c1,
            int r2,
            int c2,
            int cols,
            CancellationToken ct) where T : new() {
            if (!RowsAreSortedWithinRangeXmlFast(r1, r2, ct)) {
                foreach (T item in ReadObjectsStreamBufferedIterator<T>(a1Range, r1, c1, r2, c2, cols, ct)) {
                    yield return item;
                }
                yield break;
            }

            foreach (T item in ReadObjectsStreamXmlFast<T>(a1Range, r1, c1, r2, c2, cols, ct)) {
                yield return item;
            }
        }

        private void AddPendingTypedRow<T>(Dictionary<int, T> pendingRows, int rowIndex, T row) {
            if (_opt.MaxPendingTypedRows <= 0) {
                throw new ArgumentOutOfRangeException(nameof(_opt.MaxPendingTypedRows), "Maximum pending typed rows must be positive.");
            }

            if (!pendingRows.ContainsKey(rowIndex) && pendingRows.Count >= _opt.MaxPendingTypedRows) {
                throw ExcelReadLimitFailure.Create(nameof(ExcelReaderOptions.MaxPendingTypedRows), _opt.MaxPendingTypedRows,
                    $"Typed row streaming exceeded the configured out-of-order row buffer limit of {_opt.MaxPendingTypedRows.ToString(CultureInfo.InvariantCulture)}.");
            }

            pendingRows[rowIndex] = row;
        }

        private bool TryReadObjectsStreamOrderedXmlFast<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
            string a1Range,
            int r1,
            int c1,
            int r2,
            int c2,
            int rows,
            int cols,
            CancellationToken ct,
            out T[] results) where T : new() {
            int dataRows = rows - 1;
            results = dataRows <= 0 ? Array.Empty<T>() : new T[dataRows];
            if (dataRows <= 0) {
                return true;
            }

            bool skipEmptyRows = _opt.SkipEmptyMappedRows;
            bool[]? assignedRows = null;
            int assignedRowCount = 0;
            TypedPropertyBinding<T>?[]? bindings = null;
            bool canTrackMappedColumns = false;
            ulong mappedColumns = 0;
            bool sawHeader = false;

            try {
                using var stream = OpenReaderWorksheetStream(default);
                RewindWorksheetStream(stream);
                using var reader = OpenWorksheetXmlReader(stream);
                var worksheetRows = new WorksheetXmlRowSelector();
                bool canCancel = ct.CanBeCanceled;
                int nextRowIndex = 1;
                while (reader.Read()) {
                    if (canCancel) {
                        ct.ThrowIfCancellationRequested();
                    }

                    if (!worksheetRows.IsRowElement(reader)) {
                        continue;
                    }

                    int rowIndex = ParsePositiveIntAttribute(ReadXmlReferenceAttribute(reader).Text);
                    if (rowIndex <= 0) {
                        rowIndex = ResolveImplicitXmlRowIndex(reader, nextRowIndex, ct);
                    }

                    nextRowIndex = rowIndex + 1;
                    if (rowIndex < r1 || rowIndex > r2) {
                        SkipXmlElement(reader, "row");
                        continue;
                    }

                    if (rowIndex == r1) {
                        if (bindings != null && !sawHeader) {
                            results = Array.Empty<T>();
                            return false;
                        }

                        object?[] headerValues = ReadXmlRowValues(reader, rowIndex, c1, c2, cols, ct);
                        var headers = ExcelHeaderNameHelper.BuildUniqueHeaders(cols, c => ExcelCellValueText.FormatHeader(headerValues[c], _opt.Culture), _opt.NormalizeHeaders);
                        bindings = GetTypedHeaderBindings<T>(headers, a1Range).Bindings;
                        canTrackMappedColumns = TryGetMappedColumnMask(bindings, out mappedColumns);
                        sawHeader = true;
                        continue;
                    }

                    if (bindings == null) {
                        results = Array.Empty<T>();
                        return false;
                    }

                    int dataRowOffset = rowIndex - (r1 + 1);
                    if ((uint)dataRowOffset >= (uint)results.Length) {
                        SkipXmlElement(reader, "row");
                        continue;
                    }

                    T target = skipEmptyRows ? default! : new T();
                    if (!TryReadXmlTypedRow(reader, rowIndex, c1, c2, bindings,
                        canTrackMappedColumns, mappedColumns, skipEmptyRows, ref target, ct)) continue;

                    if (skipEmptyRows) {
                        results[assignedRowCount++] = target;
                        continue;
                    }
                    results[dataRowOffset] = target;
                    if (assignedRows == null && dataRowOffset == assignedRowCount) {
                        assignedRowCount++;
                    } else {
                        assignedRows ??= CreateAssignedRowTracker(assignedRowCount, results.Length);
                        if (!assignedRows[dataRowOffset]) {
                            assignedRows[dataRowOffset] = true;
                            assignedRowCount++;
                        }
                    }
                }

                if (skipEmptyRows) {
                    Array.Resize(ref results, assignedRowCount);
                    return true;
                }
                if (assignedRowCount != results.Length) {
                    if (assignedRows == null) {
                        for (int i = assignedRowCount; i < results.Length; i++) {
                            results[i] = new T();
                        }
                    } else {
                        for (int i = 0; i < results.Length; i++) {
                            if (!assignedRows[i]) {
                                results[i] = new T();
                            }
                        }
                    }
                }

                return true;
            } catch (XmlException) {
                results = Array.Empty<T>();
                return false;
            } catch (IOException exception) when (!ExcelReadLimitFailure.Is(exception)) {
                results = Array.Empty<T>();
                return false;
            } catch (UnauthorizedAccessException) {
                results = Array.Empty<T>();
                return false;
            } catch (ObjectDisposedException) {
                results = Array.Empty<T>();
                return false;
            }
        }

        private static bool[] CreateAssignedRowTracker(int assignedDensePrefixLength, int rowCount) {
            var assignedRows = new bool[rowCount];
            for (int i = 0; i < assignedDensePrefixLength; i++) {
                assignedRows[i] = true;
            }

            return assignedRows;
        }

        private IEnumerable<T> ReadObjectsStreamXmlFast<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
            string a1Range,
            int r1,
            int c1,
            int r2,
            int c2,
            int cols,
            CancellationToken ct) where T : new() {
            using var stream = OpenReaderWorksheetStream(default);
            RewindWorksheetStream(stream);
            using var reader = OpenWorksheetXmlReader(stream);
            var worksheetRows = new WorksheetXmlRowSelector();
            bool canCancel = ct.CanBeCanceled;
            TypedPropertyBinding<T>?[]? bindings = null;
            bool canTrackMappedColumns = false;
            ulong mappedColumns = 0;
            int nextRowIndex = 1;
            int nextDataRow = r1 + 1;

            while (reader.Read()) {
                if (canCancel) {
                    ct.ThrowIfCancellationRequested();
                }

                if (!worksheetRows.IsRowElement(reader)) {
                    continue;
                }

                int rowIndex = ParsePositiveIntAttribute(ReadXmlReferenceAttribute(reader).Text);
                if (rowIndex <= 0) {
                    rowIndex = ResolveImplicitXmlRowIndex(reader, nextRowIndex, ct);
                }

                nextRowIndex = rowIndex + 1;
                if (rowIndex < r1) {
                    SkipXmlElement(reader, "row");
                    continue;
                }

                if (rowIndex > r2) {
                    break;
                }

                if (rowIndex == r1) {
                    object?[] headerValues = ReadXmlRowValues(reader, rowIndex, c1, c2, cols, ct);
                    var headers = ExcelHeaderNameHelper.BuildUniqueHeaders(cols, c => ExcelCellValueText.FormatHeader(headerValues[c], _opt.Culture), _opt.NormalizeHeaders);
                    bindings = GetTypedHeaderBindings<T>(headers, a1Range).Bindings;
                    canTrackMappedColumns = TryGetMappedColumnMask(bindings, out mappedColumns);
                    continue;
                }

                if (bindings == null) {
                    bindings = CreateTypedHeaderBindingsFromMissingRow<T>(a1Range, cols);
                    canTrackMappedColumns = TryGetMappedColumnMask(bindings, out mappedColumns);
                }

                while (nextDataRow < rowIndex && nextDataRow <= r2) {
                    if (canCancel && ((nextDataRow - r1) & 1023) == 0) {
                        ct.ThrowIfCancellationRequested();
                    }

                    if (!_opt.SkipEmptyMappedRows) yield return new T();
                    nextDataRow++;
                }

                if (rowIndex < nextDataRow) {
                    SkipXmlElement(reader, "row");
                    continue;
                }

                bool skipEmptyRows = _opt.SkipEmptyMappedRows;
                T target = skipEmptyRows ? default! : new T();
                if (TryReadXmlTypedRow(reader, rowIndex, c1, c2, bindings,
                    canTrackMappedColumns, mappedColumns, skipEmptyRows, ref target, ct)) {
                    yield return target;
                }
                nextDataRow = rowIndex + 1;
            }

            bindings ??= CreateTypedHeaderBindingsFromMissingRow<T>(a1Range, cols);
            while (nextDataRow <= r2) {
                if (canCancel && ((nextDataRow - r1) & 1023) == 0) {
                    ct.ThrowIfCancellationRequested();
                }

                if (!_opt.SkipEmptyMappedRows) yield return new T();
                nextDataRow++;
            }
        }

    }
}
