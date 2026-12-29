using OfficeIMO.OpenXml.Internal;
using System.Runtime.CompilerServices;
using System.Xml;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        // Rows that are out of order, or not read from the package, are read once per run, so their number stays small.
        private const int MaxSeparateRowRuns = 64;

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
            string Range(ExcelContentRows.Run run) => ExcelA1.CellReference(run.FirstRow, firstColumn) + ":" + ExcelA1.CellReference(run.LastRow, lastColumn);

            // Reading a range stops at the first row past it, which can come before the rows of the range in a sheet out of order.
            if (!storedInOrder) return runs.SelectMany(run => SplitIntoChunks(ReadRange(Range(run), mode: null, ct, stopAfterRange: false), run.FirstRow, firstColumn, chunkRows));
            if (runs.Count > 1 && CanUseRangeStreamXmlReader()) {
                return ExcelReadCancellation.ObservePerItem(
                    ReadRangeStreamXmlFast(runs[0].FirstRow, firstColumn, runs[runs.Count - 1].LastRow, lastColumn, chunkRows, ct, runs: runs), ct);
            }
            return runs.SelectMany(run => ReadRangeStream(Range(run), chunkRows, ct: ct));
        }

        /// <summary>Joins the runs when reading them one by one would pass over the sheet too often.</summary>
        internal IReadOnlyList<ExcelContentRows.Run> LimitRowRuns(IReadOnlyList<ExcelContentRows.Run> runs, bool storedInOrder) =>
            runs.Count <= MaxSeparateRowRuns || storedInOrder && CanUseRangeStreamXmlReader()
                ? runs : new[] { new ExcelContentRows.Run(runs[0].FirstRow, runs[runs.Count - 1].LastRow) };

        private static IEnumerable<RangeChunk> SplitIntoChunks(object?[,] values, int firstRow, int firstColumn, int chunkRows) {
            int height = values.GetLength(0), width = values.GetLength(1);
            for (int offset = 0; offset < height; offset += chunkRows) {
                var rows = new object?[Math.Min(chunkRows, height - offset)][];
                for (int row = 0; row < rows.Length; row++) {
                    rows[row] = new object?[width];
                    for (int column = 0; column < width; column++) rows[row][column] = values[offset + row, column];
                }
                yield return new RangeChunk(firstRow + offset, rows.Length, firstColumn, width, rows);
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
