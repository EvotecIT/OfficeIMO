namespace OfficeIMO.Excel {
    /// <summary>
    /// UTF-8 range materialization helpers for <see cref="ExcelSheetReader"/>.
    /// </summary>
    internal sealed partial class ExcelSheetReader {
        // Worksheet bytes per requested cell: little enough to read whole, plausibly just the range, and
        // clearly more than the range.
        private const int SmallWorksheetBytesPerCell = 64;
        private const int WholeWorksheetBytesPerCell = 256;
        private const int WindowBytesPerCell = 512;

        // The indexed source reads the whole worksheet, so a range that ends earlier keeps the reader that can stop there.
        private bool TryCreateUtf8SourceToWorksheetEnd(
            int firstRow,
            int firstColumn,
            int lastRow,
            int width,
            CancellationToken ct,
            out ExcelUtf8RangeRowSource? source,
            bool knownToReachEnd = false,
            bool reportDamagedCells = false) {
            source = null;
            reportDamagedCells |= lastRow - firstRow >= BufferedRangeStreamRowLimit;
            if (width <= 0 || (!knownToReachEnd && !RangeCoversWorksheetEnd(firstRow, lastRow, width, reportDamagedCells))) return false;
            try {
                return ExcelUtf8RangeRowSource.TryCreate(this, firstRow, lastRow, firstColumn, width, ct, out source);
            } catch (Exception exception) when (exception is NotSupportedException
                || (exception is InvalidDataException or System.Xml.XmlException && !reportDamagedCells && !ExcelReadLimitFailure.Is(exception))) {
                // Indexing checks the whole worksheet, also outside the requested cells. The ordinary reader
                // takes the cells that a short range can still use.
                return false;
            }
        }

        private bool RangeCoversWorksheetEnd(int firstRow, int lastRow, int width, bool requireDeclaredEnd) {
            if (!CanStreamWorksheetPart()) return false;

            // For a short range the worksheet size often settles this without opening the part to look for its
            // declared end. Reads that report damaged cells need that end, so they never look below the range.
            long bytesPerCell = _partBufferReader != null && _partBufferReader.TryGetLength(_worksheetPartName, out long length)
                ? length / ((long)(lastRow - firstRow + 1) * width)
                : long.MaxValue;
            if (!requireDeclaredEnd) {
                if (bytesPerCell <= SmallWorksheetBytesPerCell) return true;
                // A window that starts lower has to pass the rows above it either way.
                if (firstRow == 1 && bytesPerCell > WindowBytesPerCell && bytesPerCell != long.MaxValue) return false;
            }
            if (TryGetWorksheetDimensionReferenceFromXml(out string dimensionReference)
                && ExcelA1.TryParseRange(dimensionReference, out _, out _, out int dimensionLastRow, out _)) {
                return lastRow >= dimensionLastRow;
            }

            return !requireDeclaredEnd && bytesPerCell <= WholeWorksheetBytesPerCell;
        }

        private bool TryFillRangeUtf8Fast(
            object?[,] result,
            int firstRow,
            int firstColumn,
            int lastRow,
            int lastColumn,
            CancellationToken ct,
            bool requireAllWorksheetCellsWithinRange = false) {
            int width = lastColumn - firstColumn + 1;
            if (!TryCreateUtf8SourceToWorksheetEnd(firstRow, firstColumn, lastRow, width, ct, out var source,
                    knownToReachEnd: requireAllWorksheetCellsWithinRange, reportDamagedCells: requireAllWorksheetCellsWithinRange)) {
                return false;
            }

            using (source) {
                if (requireAllWorksheetCellsWithinRange && !source!.CellsFitWithinRange) {
                    return false;
                }

                for (int row = firstRow; row <= lastRow; row++) {
                    if (!source!.SelectRow(row, ct, ct)) {
                        continue;
                    }

                    int rowOffset = row - firstRow;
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
                            out result[rowOffset, columnOffset]);
                    }
                }

                return true;
            }
        }
    }
}
