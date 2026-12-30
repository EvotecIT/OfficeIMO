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
        /// Reads the runs in one pass over rows stored in any order. The chunks are kept until the last row is known; blank
        /// rows between the runs, and chunks without a stored row, take no memory.
        /// </summary>
        private IEnumerable<RangeChunk> ReadRowRunsInAnyOrder(IReadOnlyList<ExcelContentRows.Run> runs, int firstColumn, int lastColumn, int chunkRows, CancellationToken ct) {
            int width = lastColumn - firstColumn + 1;
            var chunks = new SortedDictionary<int, RangeChunk>();
            if (CanUseRangeStreamXmlReader()) {
                using Stream stream = OpenReaderWorksheetStream(ct);
                RewindWorksheetStream(stream);
                using XmlReader reader = OpenWorksheetXmlReader(stream);
                var worksheetRows = new WorksheetXmlRowSelector();
                int nextRowIndex = 1;
                while (reader.Read()) {
                    ct.ThrowIfCancellationRequested();
                    if (!worksheetRows.IsRowElement(reader)) continue;
                    int rowIndex = ParsePositiveIntAttribute(ReadXmlReferenceAttribute(reader).Text);
                    if (rowIndex <= 0) rowIndex = ResolveImplicitXmlRowIndex(reader, nextRowIndex, ct);
                    nextRowIndex = rowIndex + 1;
                    if (FindChunk(rowIndex) is RangeChunk chunk) ReadXmlRowIntoChunk(reader, chunk.Rows, rowIndex, chunk.StartRow, firstColumn, lastColumn, ct);
                    else SkipXmlElement(reader, "row");
                }
            } else {
                foreach (ReaderRow row in EnumerateWorksheetRows(ct)) {
                    ct.ThrowIfCancellationRequested();
                    if (FindChunk(row.Index) is not RangeChunk chunk) continue;
                    object?[] values = chunk.Rows[row.Index - chunk.StartRow];
                    int nextColumn = 1;
                    foreach (var cell in row.Cells()) {
                        int column = cell.GetColumnIndex(ref nextColumn);
                        if (column >= firstColumn && column <= lastColumn && TryConvertCell(cell, out object? value) && value != null) values[column - firstColumn] = value;
                    }
                }
            }
            foreach (RangeChunk chunk in chunks.Values) yield return chunk;

            RangeChunk? FindChunk(int rowIndex) {
                int low = 0, high = runs.Count - 1;
                while (low < high) {
                    int middle = low + (high - low) / 2;
                    if (rowIndex > runs[middle].LastRow) low = middle + 1;
                    else high = middle;
                }
                ExcelContentRows.Run run = runs[low];
                if (rowIndex < run.FirstRow || rowIndex > run.LastRow) return null;
                int startRow = rowIndex - (rowIndex - run.FirstRow) % chunkRows;
                if (!chunks.TryGetValue(startRow, out RangeChunk? chunk)) {
                    var rows = new object?[Math.Min(chunkRows, run.LastRow - startRow + 1)][];
                    for (int row = 0; row < rows.Length; row++) rows[row] = new object?[width];
                    chunks.Add(startRow, chunk = new RangeChunk(startRow, rows.Length, firstColumn, width, rows));
                }
                return chunk;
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
