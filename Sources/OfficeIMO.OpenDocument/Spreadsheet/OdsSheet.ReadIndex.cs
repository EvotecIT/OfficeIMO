namespace OfficeIMO.OpenDocument;

public sealed partial class OdsSheet {
    private int _readContentVersion = -1;
    private int _readExternalVersion = -1;
    private ReadRun[]? _readRows;
    private readonly Dictionary<XElement, ReadRun[]> _readCells = new Dictionary<XElement, ReadRun[]>();

    private XElement? FindPrototypeRow(long rowIndex) {
        if (_readRows == null || _readContentVersion != _document.Package.ContentEditVersion ||
            _readExternalVersion != _document.Package.ExternalXmlEditVersion) {
            _readRows = IndexRuns(RowElements(), OdfNamespaces.Table + "number-rows-repeated");
            _readCells.Clear();
            _readContentVersion = _document.Package.ContentEditVersion;
            _readExternalVersion = _document.Package.ExternalXmlEditVersion;
        }
        return FindRun(_readRows, rowIndex);
    }

    private XElement? FindPrototypeCell(long rowIndex, long columnIndex) {
        XElement? row = FindPrototypeRow(rowIndex);
        if (row == null) return null;
        if (!_readCells.TryGetValue(row, out ReadRun[]? cells)) {
            cells = IndexRuns(CellElements(row), OdfNamespaces.Table + "number-columns-repeated");
            _readCells.Add(row, cells);
        }
        return FindRun(cells, columnIndex);
    }

    /// <summary>
    /// Reads the text a cell shows. A formula saved without a result is told apart from one with an empty result, and gives
    /// the formula, with A1 references when it can be written that way.
    /// </summary>
    internal string ReadText(long rowIndex, long columnIndex, out bool formulaWithoutResult) {
        formulaWithoutResult = false;
        XElement? cell = FindPrototypeCell(rowIndex, columnIndex);
        if (cell == null) return string.Empty;
        string text = OdsCell.ReadText(cell, out formulaWithoutResult);
        return formulaWithoutResult ? OdsCell.ReadFormulaText(cell) : text;
    }

    /// <summary>
    /// Reads the links in the text of the cells, or of those in a range, with the zero-based position of each. A repeated
    /// cell gives its links once, at its first position in the range. The text of cells outside the range is not read.
    /// </summary>
    internal IEnumerable<(long Row, long Column, string Href, string Text)> ReadHyperlinks(OdsUsedRange? range = null) {
        (long firstRow, long firstColumn, long lastRow, long lastColumn) = range is OdsUsedRange selected
            ? (selected.FirstRow, selected.FirstColumn, selected.LastRow, selected.LastColumn) : (0, 0, long.MaxValue, long.MaxValue);
        long rowStart = 0;
        foreach (XElement row in RowElements()) {
            if (rowStart > lastRow) yield break;
            long rowEnd = checked(rowStart + OdsRepeatModel.Read(row, OdfNamespaces.Table + "number-rows-repeated"));
            long columnStart = 0;
            foreach (XElement cell in rowEnd > firstRow ? CellElements(row) : Enumerable.Empty<XElement>()) {
                if (columnStart > lastColumn) break;
                long columnEnd = checked(columnStart + OdsRepeatModel.Read(cell, OdfNamespaces.Table + "number-columns-repeated"));
                if (columnEnd <= firstColumn) {
                    columnStart = columnEnd;
                    continue;
                }
                foreach (XElement link in cell.Elements().Where(static child => child.Name == OdfNamespaces.Text + "p" || child.Name == OdfNamespaces.Text + "list")
                    .SelectMany(static paragraph => paragraph.Descendants(OdfNamespaces.Text + "a"))) {
                    string? href = (string?)link.Attribute(OdfNamespaces.XLink + "href");
                    if (!string.IsNullOrWhiteSpace(href)) yield return (Math.Max(rowStart, firstRow), Math.Max(columnStart, firstColumn), href!, OdfTextCodec.Read(link));
                }
                columnStart = columnEnd;
            }
            rowStart = rowEnd;
        }
    }

    /// <summary>Lists the merged cells that begin in some rows of a range, with the zero-based column of each.</summary>
    /// <param name="range">Range whose columns are read.</param>
    /// <param name="rows">Zero-based sheet rows in ascending order. The result names a row by its index in this list.</param>
    internal IEnumerable<(int RowIndex, long Column, long RowSpan, long ColumnSpan)> ReadMergedCells(OdsUsedRange range, IReadOnlyList<long> rows) {
        long rowStart = 0;
        int firstIndex = 0;
        foreach (XElement row in RowElements()) {
            if (firstIndex == rows.Count) yield break;
            long rowEnd = checked(rowStart + OdsRepeatModel.Read(row, OdfNamespaces.Table + "number-rows-repeated"));
            int endIndex = firstIndex;
            while (endIndex < rows.Count && rows[endIndex] < rowEnd) endIndex++;
            long columnStart = 0;
            foreach (XElement cell in endIndex > firstIndex ? CellElements(row) : Enumerable.Empty<XElement>()) {
                if (columnStart > range.LastColumn) break;
                long columnEnd = checked(columnStart + OdsRepeatModel.Read(cell, OdfNamespaces.Table + "number-columns-repeated"));
                // A repeated cell cannot be merged with the ones next to it, so only its first position counts.
                if (columnStart >= range.FirstColumn && cell.HasAttributes) {
                    long rowSpan = ReadSpan(cell, "number-rows-spanned"), columnSpan = ReadSpan(cell, "number-columns-spanned");
                    // Every repetition of the row has the merged cells of its own.
                    for (int index = firstIndex; index < endIndex && (rowSpan > 1 || columnSpan > 1); index++) {
                        yield return (index, columnStart, rowSpan, columnSpan);
                    }
                }
                columnStart = columnEnd;
            }
            firstIndex = endIndex;
            rowStart = rowEnd;
        }

        static long ReadSpan(XElement cell, string name) =>
            long.TryParse((string?)cell.Attribute(OdfNamespaces.Table + name), System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture, out long span) && span > 0 ? span : 1;
    }

    /// <summary>
    /// Counts the rows from <paramref name="rowIndex"/> that are blank, or the repeats of its row when it has a value.
    /// Rows after the last stored one are blank without end.
    /// </summary>
    internal long CountRowRun(long rowIndex, out bool blank) {
        blank = true;
        if (FindPrototypeRow(rowIndex) == null) return long.MaxValue - rowIndex;
        ReadRun[] runs = _readRows!;
        long end = rowIndex;
        for (int index = FindRunIndex(runs, rowIndex); index < runs.Length; index++) {
            if (CellElements(runs[index].Element).Any(cell => OdsCell.ReadText(cell, out bool withoutResult).Length > 0 || withoutResult)) {
                if (end > rowIndex) return end - rowIndex;
                blank = false;
                return runs[index].End - rowIndex;
            }
            end = runs[index].End;
        }
        return long.MaxValue - rowIndex;
    }

    private static ReadRun[] IndexRuns(IEnumerable<XElement> elements, XName repeatAttribute) {
        var runs = new List<ReadRun>();
        long end = 0;
        foreach (XElement element in elements) {
            end = checked(end + OdsRepeatModel.Read(element, repeatAttribute));
            runs.Add(new ReadRun(end, element));
        }
        return runs.ToArray();
    }

    private static XElement? FindRun(ReadRun[] runs, long index) {
        int run = FindRunIndex(runs, index);
        return run < runs.Length ? runs[run].Element : null;
    }

    private static int FindRunIndex(ReadRun[] runs, long index) {
        int low = 0, high = runs.Length - 1;
        while (low <= high) {
            int middle = low + (high - low) / 2;
            if (index >= runs[middle].End) low = middle + 1;
            else high = middle - 1;
        }
        return low;
    }

    private readonly struct ReadRun {
        internal ReadRun(long end, XElement element) { End = end; Element = element; }
        internal long End { get; }
        internal XElement Element { get; }
    }
}
