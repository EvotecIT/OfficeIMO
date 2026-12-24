namespace OfficeIMO.Excel {
    /// <summary>
    /// UTF-8 streaming range helpers for <see cref="ExcelSheetReader"/>.
    /// </summary>
    internal sealed partial class ExcelSheetReader {
        private static IEnumerable<RangeChunk> ReadRangeStreamUtf8(
            ExcelUtf8RangeRowSource source,
            int firstRow,
            int firstColumn,
            int lastRow,
            int lastColumn,
            int chunkRows,
            CancellationToken ct) {
            int width = lastColumn - firstColumn + 1;
            for (int startRow = firstRow; startRow <= lastRow; startRow += chunkRows) {
                ct.ThrowIfCancellationRequested();
                int currentRowCount = System.Math.Min(chunkRows, lastRow - startRow + 1);
                var rows = new object?[currentRowCount][];
                bool foundRow = false;
                for (int rowOffset = 0; rowOffset < currentRowCount; rowOffset++) {
                    var rowValues = new object?[width];
                    int rowIndex = startRow + rowOffset;
                    if (source.SelectRow(rowIndex, ct, ct)) {
                        foundRow = true;
                        for (int columnOffset = 0; columnOffset < width; columnOffset++) {
                            source.ReadValue(
                                columnOffset,
                                XmlDataReaderTargetKind.None,
                                out _,
                                out _,
                                out _,
                                out _,
                                out _,
                                out _,
                                out rowValues[columnOffset]);
                        }
                    }

                    rows[rowOffset] = rowValues;
                }

                // A short range from the first row that fits one chunk yields nothing when no row is stored.
                if (!foundRow && firstRow == 1 && currentRowCount == lastRow && lastRow <= BufferedRangeStreamRowLimit) yield break;
                yield return new RangeChunk(startRow, currentRowCount, firstColumn, width, rows);
            }
        }
    }
}
