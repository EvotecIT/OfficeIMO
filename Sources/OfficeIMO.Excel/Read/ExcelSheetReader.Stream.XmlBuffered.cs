using System.Xml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Streaming APIs for large ranges.
    /// </summary>
    internal sealed partial class ExcelSheetReader {
        private IEnumerable<RangeChunk> ReadRangeStreamXmlFast(int r1, int c1, int r2, int c2, int chunkRows, CancellationToken ct, bool preserveDateSerial = false,
            bool trackStoredValues = false, IReadOnlyList<ExcelContentRows.Run>? runs = null) {
            // Rows between two runs are passed over, and chunks start again with each run.
            int currentRun = 0;
            int runStart = runs == null ? r1 : runs[0].FirstRow, runEnd = runs == null ? r2 : runs[0].LastRow;
            using var stream = OpenReaderWorksheetStream(default);
            RewindWorksheetStream(stream);
            using var reader = OpenWorksheetXmlReader(stream);
            var worksheetRows = new WorksheetXmlRowSelector();
            bool canCancel = ct.CanBeCanceled;
            int width = c2 - c1 + 1;
            int currentWindow = -1;
            int currentStartRow = 0;
            object?[][]? currentRows = null;
            bool[][]? currentPresence = null;
            int nextRowIndex = 1;
            int requestedRowCount = r2 - r1 + 1;
            var seenRows = CreateCompletedRowTracker(requestedRowCount);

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
                    if (rowIndex > r2) {
                        break;
                    }

                    SkipXmlElement(reader, "row");
                    continue;
                }

                if (rowIndex > runEnd) {
                    if (currentRows != null) {
                        yield return new RangeChunk(currentStartRow, currentRows.Length, c1, width, currentRows) { CellPresence = currentPresence };
                        currentRows = null;
                    }
                    while (rowIndex > runs![currentRun].LastRow) currentRun++;
                    runStart = runs[currentRun].FirstRow;
                    runEnd = runs[currentRun].LastRow;
                }
                if (rowIndex < runStart) {
                    SkipXmlElement(reader, "row");
                    continue;
                }

                int window = (rowIndex - runStart) / chunkRows;
                if (currentRows != null && window != currentWindow) {
                    yield return new RangeChunk(currentStartRow, currentRows.Length, c1, width, currentRows) { CellPresence = currentPresence };
                    currentRows = null;
                }

                if (currentRows == null) {
                    currentWindow = window;
                    currentStartRow = runStart + (window * chunkRows);
                    int rowCount = Math.Min(chunkRows, runEnd - currentStartRow + 1);
                    currentRows = new object?[rowCount][];
                    if (trackStoredValues) currentPresence = new bool[rowCount][];
                    for (int i = 0; i < rowCount; i++) {
                        currentRows[i] = new object?[width];
                        if (currentPresence != null) currentPresence[i] = new bool[width];
                    }
                }

                ReadXmlRowIntoChunk(reader, currentRows, rowIndex, currentStartRow, c1, c2, ct, preserveDateSerial,
                    currentPresence?[rowIndex - currentStartRow]);
                seenRows.MarkSeen(rowIndex - r1);
                if (seenRows.AllRowsSeen) {
                    break;
                }
            }

            if (currentRows != null) {
                yield return new RangeChunk(currentStartRow, currentRows.Length, c1, width, currentRows) { CellPresence = currentPresence };
            }
        }

        private bool TryReadOrderedBufferedRangeStreamXmlFast(
            int r1,
            int c1,
            int r2,
            int c2,
            int chunkRows,
            int estimatedRows,
            CancellationToken ct,
            out RangeChunk[] chunks) {
            chunks = Array.Empty<RangeChunk>();
            int width = c2 - c1 + 1;
            int windowCount = ((estimatedRows - 1) / chunkRows) + 1;
            var chunksByWindow = new RangeChunk?[windowCount];
            int populatedWindows = 0;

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
                        if (rowIndex > r2) break;

                        SkipXmlElement(reader, "row");
                        continue;
                    }

                    int window = (rowIndex - r1) / chunkRows;
                    if ((uint)window >= (uint)chunksByWindow.Length) {
                        SkipXmlElement(reader, "row");
                        continue;
                    }

                    var chunk = chunksByWindow[window];
                    if (chunk == null) {
                        int startRow = r1 + (window * chunkRows);
                        int rowCount = Math.Min(chunkRows, r2 - startRow + 1);
                        var rows = new object?[rowCount][];
                        for (int row = 0; row < rowCount; row++) {
                            rows[row] = new object?[width];
                        }

                        chunk = new RangeChunk(startRow, rowCount, c1, width, rows);
                        chunksByWindow[window] = chunk;
                        populatedWindows++;
                    }

                    ReadXmlRowIntoChunk(reader, chunk.Rows, rowIndex, chunk.StartRow, c1, c2, ct);
                }

                if (populatedWindows == 0) {
                    return true;
                }

                int index = 0;
                chunks = new RangeChunk[populatedWindows];
                for (int window = 0; window < chunksByWindow.Length; window++) {
                    var chunk = chunksByWindow[window];
                    if (chunk != null) {
                        chunks[index++] = chunk;
                    }
                }

                return true;
            } catch (XmlException) {
                chunks = Array.Empty<RangeChunk>();
                return false;
            } catch (IOException exception) when (!ExcelReadLimitFailure.Is(exception)) {
                chunks = Array.Empty<RangeChunk>();
                return false;
            } catch (UnauthorizedAccessException) {
                chunks = Array.Empty<RangeChunk>();
                return false;
            } catch (ObjectDisposedException) {
                chunks = Array.Empty<RangeChunk>();
                return false;
            }
        }

        private bool TryReadBufferedRangeStreamXmlFast(
            int r1,
            int c1,
            int r2,
            int c2,
            int chunkRows,
            int estimatedRows,
            CancellationToken ct,
            out RangeChunk[] chunks) {
            int width = c2 - c1 + 1;
            int windowCount = ((estimatedRows - 1) / chunkRows) + 1;
            chunks = new RangeChunk[windowCount];
            for (int window = 0; window < chunks.Length; window++) {
                int startRow = r1 + (window * chunkRows);
                int rowCount = Math.Min(chunkRows, r2 - startRow + 1);
                var rows = new object?[rowCount][];
                for (int row = 0; row < rowCount; row++) {
                    rows[row] = new object?[width];
                }

                chunks[window] = new RangeChunk(startRow, rowCount, c1, width, rows);
            }

            try {
                using var stream = OpenReaderWorksheetStream(default);
                RewindWorksheetStream(stream);
                using var reader = OpenWorksheetXmlReader(stream);
                var worksheetRows = new WorksheetXmlRowSelector();
                bool canCancel = ct.CanBeCanceled;
                int nextRowIndex = 1;
                if (canCancel) {
                    while (reader.Read()) {
                        ct.ThrowIfCancellationRequested();

                        if (!worksheetRows.IsRowElement(reader)) {
                            continue;
                        }

                        int rowIndex = ParsePositiveIntAttribute(ReadXmlReferenceAttribute(reader).Text);
                        if (rowIndex <= 0) {
                            rowIndex = ResolveImplicitXmlRowIndex(reader, nextRowIndex, ct);
                        }

                        nextRowIndex = rowIndex + 1;
                        if (rowIndex < r1 || rowIndex > r2) {
                            if (rowIndex > r2) break;

                            SkipXmlElement(reader, "row");
                            continue;
                        }

                        int rowOffset = rowIndex - r1;
                        int window = rowOffset / chunkRows;
                        if ((uint)window >= (uint)chunks.Length) {
                            SkipXmlElement(reader, "row");
                            continue;
                        }

                        var chunk = chunks[window];
                        ReadXmlRowIntoChunk(reader, chunk.Rows, rowIndex, chunk.StartRow, c1, c2, ct);
                    }
                } else {
                    while (reader.Read()) {
                        if (!worksheetRows.IsRowElement(reader)) {
                            continue;
                        }

                        int rowIndex = ParsePositiveIntAttribute(ReadXmlReferenceAttribute(reader).Text);
                        if (rowIndex <= 0) {
                            rowIndex = ResolveImplicitXmlRowIndex(reader, nextRowIndex, ct);
                        }

                        nextRowIndex = rowIndex + 1;
                        if (rowIndex < r1 || rowIndex > r2) {
                            if (rowIndex > r2) break;

                            SkipXmlElement(reader, "row");
                            continue;
                        }

                        int rowOffset = rowIndex - r1;
                        int window = rowOffset / chunkRows;
                        if ((uint)window >= (uint)chunks.Length) {
                            SkipXmlElement(reader, "row");
                            continue;
                        }

                        var chunk = chunks[window];
                        ReadXmlRowIntoChunk(reader, chunk.Rows, rowIndex, chunk.StartRow, c1, c2, CancellationToken.None);
                    }
                }

                return true;
            } catch (XmlException) {
                chunks = Array.Empty<RangeChunk>();
                return false;
            } catch (IOException exception) when (!ExcelReadLimitFailure.Is(exception)) {
                chunks = Array.Empty<RangeChunk>();
                return false;
            } catch (UnauthorizedAccessException) {
                chunks = Array.Empty<RangeChunk>();
                return false;
            } catch (ObjectDisposedException) {
                chunks = Array.Empty<RangeChunk>();
                return false;
            }
        }
    }
}
