using OfficeIMO.OpenXml.Internal;
using System.Runtime.CompilerServices;
using System.Xml;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        /// <summary>
        /// Finds the rows that hold values or formulas, in one pass that also replaces the scan for the used range.
        /// </summary>
        internal ExcelContentRows FindContentRows(CancellationToken ct = default) {
            ct.ThrowIfCancellationRequested();
            if (_canStreamWorksheetPart && !IsLiveGridSnapshot()) {
                var streamed = new ExcelContentRows();
                if (TryComputeUsedRangeReferenceFromXml(out _, ct, streamed)) return streamed;
            }

            var content = new ExcelContentRows();
            if (!_hasLiveWorksheetPart || !TryFindLoadedContentRows(content)) ComputePackageWorksheetDimension(ct, content);
            return content;
        }

        // Keep the editable worksheet type out of the package-only call site.
        [MethodImpl(MethodImplOptions.NoInlining)]
        private bool TryFindLoadedContentRows(ExcelContentRows content) {
            if (!_worksheetPart.TryGetWorksheetGrid(out ExcelWorksheetGrid grid)) return false;
            using Locking.ReadScope read = grid.EnterRead();
            ExcelSheet.ComputeSheetDimensionReference(grid, content);
            return true;
        }

        /// <summary>
        /// Reads the given runs of rows. Several runs of a sheet stored in order are read in one pass over it; rows between
        /// the runs take no memory.
        /// </summary>
        /// <param name="runs">The runs from top to bottom.</param>
        /// <param name="storedInOrder">Whether the rows of the sheet are known to be stored from top to bottom.</param>
        /// <param name="firstColumn">The first column to read.</param>
        /// <param name="lastColumn">The last column to read.</param>
        /// <param name="chunkRows">The most rows per chunk.</param>
        /// <param name="ct">Cancellation token observed while reading.</param>
        internal IEnumerable<RangeChunk> ReadRowRuns(IReadOnlyList<ExcelContentRows.Run> runs, bool storedInOrder, int firstColumn, int lastColumn, int chunkRows, CancellationToken ct) {
            if (storedInOrder && runs.Count == 1) {
                return ReadRangeStream(ExcelA1.CellReference(runs[0].FirstRow, firstColumn) + ":" + ExcelA1.CellReference(runs[0].LastRow, lastColumn), chunkRows, ct: ct);
            }
            if (storedInOrder && CanUseRangeStreamXmlReader()) {
                return ExcelReadCancellation.ObservePerItem(
                    ReadRangeStreamXmlFast(runs[0].FirstRow, firstColumn, runs[runs.Count - 1].LastRow, lastColumn, chunkRows, ct, runs: runs), ct);
            }
            // Reading a range stops at the first row past it, which can come before the rows of the range in a sheet out of order.
            return ReadRowRunsInAnyOrder(runs, firstColumn, lastColumn, chunkRows, ct);
        }

        /// <summary>
        /// Reads the runs in one pass over rows stored in any order. The values are kept until the last row is known, without
        /// the blank cells between them; a chunk gets its full rows when it is returned.
        /// </summary>
        private IEnumerable<RangeChunk> ReadRowRunsInAnyOrder(IReadOnlyList<ExcelContentRows.Run> runs, int firstColumn, int lastColumn, int chunkRows, CancellationToken ct) {
            int width = lastColumn - firstColumn + 1;
            var chunks = new SortedDictionary<int, (int RowCount, List<(int Row, int Column, object Value)> Cells)>();
            var values = new object?[width];
            if (CanUseRangeStreamXmlReader()) {
                using Stream stream = OpenReaderWorksheetStream(ct);
                RewindWorksheetStream(stream);
                using XmlReader reader = OpenWorksheetXmlReader(stream);
                var worksheetRows = new WorksheetXmlRowSelector();
                var single = new[] { values };
                int nextRowIndex = 1;
                while (reader.Read()) {
                    ct.ThrowIfCancellationRequested();
                    if (!worksheetRows.IsRowElement(reader)) continue;
                    int rowIndex = ParsePositiveIntAttribute(ReadXmlReferenceAttribute(reader).Text);
                    if (rowIndex <= 0) rowIndex = ResolveImplicitXmlRowIndex(reader, nextRowIndex, ct);
                    nextRowIndex = rowIndex + 1;
                    if (FindRun(rowIndex) is not ExcelContentRows.Run run) {
                        SkipXmlElement(reader, "row");
                        continue;
                    }
                    ReadXmlRowIntoChunk(reader, single, rowIndex, rowIndex, firstColumn, lastColumn, ct);
                    Keep(run, rowIndex);
                }
            } else {
                foreach (ReaderRow row in EnumerateWorksheetRows(ct)) {
                    ct.ThrowIfCancellationRequested();
                    if (FindRun(row.Index) is not ExcelContentRows.Run run) continue;
                    int nextColumn = 1;
                    foreach (var cell in row.Cells()) {
                        int column = cell.GetColumnIndex(ref nextColumn);
                        if (column >= firstColumn && column <= lastColumn && TryConvertCell(cell, out object? value) && value != null) values[column - firstColumn] = value;
                    }
                    Keep(run, row.Index);
                }
            }
            foreach (int startRow in chunks.Keys.ToArray()) {
                ct.ThrowIfCancellationRequested();
                (int rowCount, List<(int Row, int Column, object Value)> cells) = chunks[startRow];
                chunks.Remove(startRow);
                var rows = new object?[rowCount][];
                for (int row = 0; row < rows.Length; row++) rows[row] = new object?[width];
                foreach ((int row, int column, object value) in cells) rows[row][column] = value;
                yield return new RangeChunk(startRow, rowCount, firstColumn, width, rows);
            }

            ExcelContentRows.Run? FindRun(int rowIndex) {
                int low = 0, high = runs.Count - 1;
                while (low < high) {
                    int middle = low + (high - low) / 2;
                    if (rowIndex > runs[middle].LastRow) low = middle + 1;
                    else high = middle;
                }
                ExcelContentRows.Run run = runs[low];
                return rowIndex < run.FirstRow || rowIndex > run.LastRow ? null : run;
            }

            void Keep(ExcelContentRows.Run run, int rowIndex) {
                int startRow = rowIndex - (rowIndex - run.FirstRow) % chunkRows;
                if (!chunks.TryGetValue(startRow, out (int RowCount, List<(int Row, int Column, object Value)> Cells) chunk)) {
                    chunk = (Math.Min(chunkRows, run.LastRow - startRow + 1), new List<(int Row, int Column, object Value)>());
                    chunks.Add(startRow, chunk);
                }
                for (int column = 0; column < width; column++) {
                    if (values[column] is not { } value) continue;
                    chunk.Cells.Add((rowIndex - startRow, column, value));
                    values[column] = null;
                }
            }
        }

        /// <summary>
        /// Moves past the cell element the reader is on, to the node after it, and tells whether it holds a formula, a value
        /// or text. A cell with only a style, or with an empty value, holds nothing.
        /// </summary>
        private static bool SkipCellAndFindContent(XmlReader reader) {
            bool content = false;
            if (reader.IsEmptyElement) {
                content = reader.GetAttribute("t") == "e";
                reader.Read();
                return content;
            }
            int depth = reader.Depth;
            while (reader.Read() && reader.Depth > depth) {
                content |= reader.NodeType == XmlNodeType.Element ? reader.LocalName == "f"
                    : reader.NodeType is XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.SignificantWhitespace;
            }
            reader.Read();
            return content;
        }

        /// <summary>Whether a cell's markup holds a formula, a value or text rather than only a style.</summary>
        internal static bool HoldsContent(OfficeXmlNode cell) {
            for (OfficeXmlNode child = cell.FirstChild; child.Exists; child = child.NextSibling) {
                if (child.NamespaceId != SpreadsheetXml) continue;
                if (child.LocalName == "f" || child.LocalName is "v" or "is" && child.InnerText.Length > 0) return true;
            }
            return cell.Attribute("t") == "e";
        }
    }
}
