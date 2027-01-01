using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel;

/// <summary>
/// Chunked extraction helpers intended for AI ingestion.
/// </summary>
internal static class ExcelExtractionExtensions {
    /// <summary>
    /// Options controlling Excel extraction behavior.
    /// </summary>
    public sealed class ExcelExtractOptions {
        /// <summary>
        /// When true, the first row of the range is treated as headers. Default: true.
        /// </summary>
        public bool HasHeaderRow { get; set; } = true;

        /// <summary>
        /// Number of worksheet rows per emitted chunk when streaming. Default: 200.
        /// </summary>
        public int ChunkRows { get; set; } = 200;

        /// <summary>
        /// When true, emit a Markdown preview table in <see cref="ExcelExtractChunk.Markdown"/>. Default: true.
        /// </summary>
        public bool EmitMarkdownTable { get; set; } = true;

        /// <summary>
        /// When set, values the reader left typed are written as Excel displays them under the General format:
        /// numbers with up to 15 significant digits in this culture and booleans as TRUE or FALSE.
        /// </summary>
        public IFormatProvider? DisplayProvider { get; set; }
    }

    /// <summary>
    /// Extracts an Excel sheet range into row-chunked <see cref="ExcelExtractChunk"/> instances.
    /// </summary>
    /// <param name="reader">Workbook reader.</param>
    /// <param name="sheetName">Sheet to extract.</param>
    /// <param name="a1Range">A1 range; when null, uses the sheet's used range.</param>
    /// <param name="extract">Extraction options.</param>
    /// <param name="chunking">Chunking options.</param>
    /// <param name="sourcePath">Optional source path for citations.</param>
    /// <param name="cancellationToken">Cancellation token.</param>
    public static IEnumerable<ExcelExtractChunk> ExtractChunks(
        this ExcelDocumentReader reader,
        string sheetName,
        string? a1Range = null,
        ExcelExtractOptions? extract = null,
        ExcelExtractChunkingOptions? chunking = null,
        string? sourcePath = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(reader);
        if (string.IsNullOrWhiteSpace(sheetName)) throw new ArgumentNullException(nameof(sheetName));

        extract ??= new ExcelExtractOptions();
        chunking ??= new ExcelExtractChunkingOptions();
        if (extract.ChunkRows < 1) extract.ChunkRows = 1;
        if (chunking.MaxChars < 256) chunking.MaxChars = 256;
        if (chunking.MaxTableRows < 1) chunking.MaxTableRows = 1;

        var sheet = reader.GetSheet(sheetName);
        long available = chunking.MaxProjectedCells - chunking.ProjectedCells;
        ExtractRange selected = SelectRows(sheet, a1Range, extract.HasHeaderRow, available, cancellationToken);
        long allRows = selected.CountRows();
        if (selected.CountCells() > available && chunking.ShareCells != null) available = chunking.ShareCells(available);
        selected = selected.Take(Math.Min(available / selected.ColumnCount, MaxSourceCells / selected.SourceWidth));
        long keptRows = selected.CountRows();
        chunking.RowsCut = keptRows < allRows;
        // A header without a row below it says nothing about the sheet.
        if (keptRows == 0 || chunking.RowsCut && extract.HasHeaderRow && keptRows == 1)
            throw OfficeInspectionLimit.Exceeded("excel", nameof(chunking.MaxProjectedCells), chunking.MaxProjectedCells);
        // Headers come from the first row in the overall range.
        (int r1, int c1, int r2, int c2) = (selected.Runs[0].FirstRow, selected.FirstColumn, selected.Runs[selected.Runs.Count - 1].LastRow, selected.LastColumn);
        string range = FormatChunkRange(r1, r2, c1, c2);
        int width = selected.ColumnCount;
        chunking.ProjectedCells += selected.CountCells();
        int[]? columnNumbers = selected.Columns;
        long blankRows = (long)r2 - r1 + 1 - keptRows;
        string? blankRowsWarning = blankRows == 0 ? null
            : blankRows.ToString("N0", CultureInfo.InvariantCulture) + " rows in long blank stretches of the sheet were left out.";
        string? blankColumnsWarning = columnNumbers == null ? null
            : (selected.SourceWidth - width).ToString("N0", CultureInfo.InvariantCulture) + " columns in long blank stretches of the sheet were left out.";
        string? cutWarning = !chunking.RowsCut ? null
            : "Only the first " + keptRows.ToString("N0", CultureInfo.InvariantCulture) + " of " + allRows.ToString("N0", CultureInfo.InvariantCulture)
                + " rows of worksheet '" + sheetName + "' were read, because its cells need more positions than excel.MaxProjectedCells ("
                + chunking.MaxProjectedCells.ToString("N0", CultureInfo.InvariantCulture) + ") leaves for this workbook. Raise it in the reader options, or select a smaller range.";
        var headers = new List<string>(width);
        var hasHeaderValue = new bool[width];
        bool headersResolved = false;
        int headerRow = 0;

        int chunkIndex = 0;
        foreach (var chunk in sheet.ReadRowRuns(selected.Runs, selected.StoredInOrder, c1, c2, extract.ChunkRows, cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();

            if (chunk.RowCount <= 0 || chunk.ColCount <= 0) {
                chunkIndex++;
                continue;
            }

            if (!headersResolved) {
                headersResolved = true;
                // A blank header row need not be stored, and the first chunk then starts below it.
                if (extract.HasHeaderRow && chunk.StartRow == r1 && chunk.Rows.Length > 0) {
                    headers.Clear();
                    headerRow = r1;
                    var hdrRow = chunk.Rows[0];
                    for (int c = 0; c < width; c++) {
                        int source = SourceIndex(c);
                        headers.Add(ToCellString(hdrRow[source], $"Column{source + 1}", extract.DisplayProvider));
                        hasHeaderValue[c] = hdrRow[source] != null;
                    }
                } else {
                    headers.Clear();
                    for (int c = 0; c < width; c++) headers.Add($"Column{SourceIndex(c) + 1}");
                }
            }

            // Build structured rows and optional markdown. Exclude header row on the first chunk when HasHeaderRow.
            int startRowOffset = (extract.HasHeaderRow && chunk.StartRow == r1) ? 1 : 0;
            var rowList = new List<IReadOnlyList<string>>(capacity: Math.Max(0, chunk.RowCount - startRowOffset));
            for (int r = startRowOffset; r < chunk.RowCount; r++) {
                var row = chunk.Rows[r];
                var cells = new string[width];
                for (int c = 0; c < width; c++) cells[c] = ToCellString(row[SourceIndex(c)], string.Empty, extract.DisplayProvider);
                rowList.Add(cells);
            }

            bool truncated = false;
            int totalRows = rowList.Count;
            if (rowList.Count > chunking.MaxTableRows) {
                // Avoid duplicating memory by allocating a second list for large ranges.
                rowList.RemoveRange(chunking.MaxTableRows, rowList.Count - chunking.MaxTableRows);
                truncated = true;
            }

            string title = $"{sheetName} {range}";
            string[] columns = headers.ToArray();
            var warnings = new List<string>(4);
            if (cutWarning != null) warnings.Add(cutWarning);
            if (blankRowsWarning != null) warnings.Add(blankRowsWarning);
            if (blankColumnsWarning != null) warnings.Add(blankColumnsWarning);
            cutWarning = blankRowsWarning = blankColumnsWarning = null;
            string? truncationWarning = truncated ? "Table rows truncated to MaxTableRows." : null;
            if (!extract.EmitMarkdownTable) {
                var table = new ExcelExtractTable {
                    Title = title,
                    Columns = columns,
                    Rows = rowList,
                    FirstRow = chunk.StartRow + startRowOffset,
                    HeaderRow = headerRow,
                    HasHeaderValue = hasHeaderValue,
                    FirstColumn = c1,
                    ColumnNumbers = columnNumbers,
                    TotalRowCount = totalRows,
                    Truncated = truncated
                };
                string sourceRange = FormatChunkRange(chunk.StartRow, chunk.StartRow + startRowOffset + rowList.Count - 1, c1, c2);
                if (truncationWarning != null) warnings.Add(truncationWarning);
                yield return CreateChunk(sourcePath, sheetName, sourceRange, chunkIndex++, chunk.StartRow, RenderPlainTable(table), null, table,
                    warnings.Count == 0 ? null : warnings.ToArray());
                continue;
            }

            // Markdown is split between rows so every row stays in some chunk; the header repeats in each part.
            // A single row longer than MaxChars is kept whole in its own chunk.
            int firstSourceRow = chunk.StartRow + startRowOffset;
            int partStart = 0;
            bool firstPart = true;
            while (firstPart || partStart < rowList.Count) {
                int partEnd = MeasureMarkdownPart(title, columns, rowList, partStart, chunking.MaxChars,
                    truncated ? Environment.NewLine.Length + TruncationNote.Length : 0, out bool oversizedRow, out bool oversizedHeader);
                bool lastPart = partEnd >= rowList.Count;
                List<IReadOnlyList<string>> partRows = partStart == 0 && lastPart
                    ? rowList
                    : rowList.GetRange(partStart, partEnd - partStart);
                var table = new ExcelExtractTable {
                    Title = title,
                    Columns = columns,
                    Rows = partRows,
                    FirstRow = firstSourceRow + partStart,
                    HeaderRow = headerRow,
                    HasHeaderValue = hasHeaderValue,
                    FirstColumn = c1,
                    ColumnNumbers = columnNumbers,
                    // The last part also accounts for rows MaxTableRows dropped from the block.
                    TotalRowCount = lastPart ? partRows.Count + (totalRows - rowList.Count) : partRows.Count,
                    Truncated = truncated && lastPart
                };
                string md = RenderMarkdownTable(table);
                if (truncationWarning != null && lastPart) warnings.Add(truncationWarning);
                if (oversizedHeader) warnings.Add("The table title and header exceed MaxChars; they were kept whole.");
                else if (oversizedRow) warnings.Add("A table row with its header exceeds MaxChars; the row was kept whole in its own chunk.");
                int sourceStart = firstPart ? chunk.StartRow : firstSourceRow + partStart;
                string sourceRange = FormatChunkRange(sourceStart, firstSourceRow + partEnd - 1, c1, c2);
                yield return CreateChunk(sourcePath, sheetName, sourceRange, chunkIndex++, sourceStart,
                    md, md, table, warnings.Count == 0 ? null : warnings.ToArray());
                warnings.Clear();
                firstPart = false;
                partStart = partEnd;
            }
        }

        int SourceIndex(int index) => columnNumbers == null ? index : columnNumbers[index] - c1;
    }

    // Reading a row takes memory for every column up to the last, also for blank ones that are left out afterwards.
    private const long MaxSourceCells = 1_000_000_000;

    /// <summary>The cell positions a sheet needs, without reading its values.</summary>
    internal static long CountCells(this ExcelDocumentReader reader, string sheetName, string? a1Range, bool hasHeaderRow, long available,
        CancellationToken cancellationToken) =>
        SelectRows(reader.GetSheet(sheetName), a1Range, hasHeaderRow, available, cancellationToken).CountCells();

    /// <summary>
    /// Chooses the rows and columns to read. Without a range these are the cells that hold something, without the long blank
    /// stretches between them. A range is read as given; when that takes too many cells, blank rows and columns are left out of it too.
    /// </summary>
    private static ExtractRange SelectRows(ExcelSheetReader sheet, string? a1Range, bool hasHeaderRow, long available, CancellationToken cancellationToken) {
        ExtractRange? requested = null;
        if (!string.IsNullOrWhiteSpace(a1Range)) {
            (int r1, int c1, int r2, int c2) = ExcelA1.ParseRange(a1Range!);
            requested = new ExtractRange(c1, c2, new[] { new ExcelContentRows.Run(r1, r2) });
            if (requested.Value.CountCells() <= available) return requested.Value;
        }

        ExcelContentRows content = sheet.FindContentRows(cancellationToken);
        if (requested is not ExtractRange range) {
            return content.IsEmpty ? new ExtractRange(1, 1, new[] { new ExcelContentRows.Run(1, 1) })
                : new ExtractRange(content.FirstColumn, content.LastColumn, content.Runs, content.StoredInOrder,
                    content.SelectColumns(content.FirstColumn, content.LastColumn));
        }

        int firstRow = range.Runs[0].FirstRow, lastRow = range.Runs[0].LastRow, column = range.FirstColumn;
        var kept = new ExcelContentRows();
        // The first row names the columns, so it stays even when it is blank.
        if (hasHeaderRow) kept.Add(firstRow, firstRow, column, column);
        foreach (ExcelContentRows.Run run in content.Runs) {
            if (run.LastRow < firstRow || run.FirstRow > lastRow) continue;
            kept.Add(Math.Max(run.FirstRow, firstRow), Math.Min(run.LastRow, lastRow), column, column);
        }
        if (kept.IsEmpty) kept.Add(firstRow, firstRow, column, column);
        int lastColumn = Math.Max(column, Math.Min(range.LastColumn, content.LastColumn));
        return new ExtractRange(column, lastColumn, kept.Runs, content.StoredInOrder, content.SelectColumns(column, lastColumn));
    }

    private readonly struct ExtractRange {
        internal ExtractRange(int firstColumn, int lastColumn, IReadOnlyList<ExcelContentRows.Run> runs, bool storedInOrder = true,
            int[]? columns = null) {
            Columns = columns;
            FirstColumn = firstColumn;
            LastColumn = lastColumn;
            Runs = runs;
            StoredInOrder = storedInOrder;
        }

        internal int FirstColumn { get; }
        internal int LastColumn { get; }
        /// <summary>The columns that stay when blank ones are left out, otherwise null.</summary>
        internal int[]? Columns { get; }
        internal int SourceWidth => LastColumn - FirstColumn + 1;
        internal int ColumnCount => Columns?.Length ?? SourceWidth;
        internal IReadOnlyList<ExcelContentRows.Run> Runs { get; }
        internal bool StoredInOrder { get; }
        internal long CountRows() => Runs.Sum(static run => (long)run.Count);
        internal long CountCells() => CountRows() * ColumnCount;

        /// <summary>The first rows of the range.</summary>
        internal ExtractRange Take(long rows) {
            if (CountRows() <= rows) return this;
            var runs = new List<ExcelContentRows.Run>();
            foreach (ExcelContentRows.Run run in Runs) {
                if (rows <= 0) break;
                int count = (int)Math.Min(rows, run.Count);
                runs.Add(new ExcelContentRows.Run(run.FirstRow, run.FirstRow + count - 1));
                rows -= count;
            }
            return new ExtractRange(FirstColumn, LastColumn, runs, StoredInOrder, Columns);
        }
    }

    private static string FormatChunkRange(int startRow, int endRow, int startColumn, int endColumn) =>
        ExcelA1.CellReference(startRow, startColumn) + ":" + ExcelA1.CellReference(endRow, endColumn);

    private static ExcelExtractChunk CreateChunk(string? sourcePath, string sheetName, string range, int chunkIndex, int startRow,
        string text, string? markdown, ExcelExtractTable table, string[]? warnings) =>
        new ExcelExtractChunk {
            Id = BuildStableId("excel", sourcePath, sheetName, chunkIndex, startRow),
            Location = new ExcelExtractLocation {
                Path = sourcePath,
                Sheet = sheetName,
                A1Range = range,
                BlockIndex = chunkIndex
            },
            Text = text,
            Markdown = markdown,
            Tables = new[] { table },
            Warnings = warnings
        };

    /// <summary>
    /// Returns the end (exclusive) of the longest run of rows from <paramref name="start"/> whose Markdown table,
    /// including the title and header, fits in <paramref name="maxChars"/>; at least one row is always taken.
    /// A part that ends the block also reserves <paramref name="finalPartSuffix"/> for the truncation note.
    /// </summary>
    private static int MeasureMarkdownPart(string title, IReadOnlyList<string> columns, IReadOnlyList<IReadOnlyList<string>> rows,
        int start, int maxChars, int finalPartSuffix, out bool oversizedRow, out bool oversizedHeader) {
        oversizedRow = false;
        int newLine = Environment.NewLine.Length;
        int length = "### ".Length + title.Length + newLine * 2;
        length += 1 + newLine;
        foreach (string header in columns) length += EscapedLength(header) + 3;
        length += 1 + newLine + columns.Count * " --- |".Length;
        // Rendered Markdown drops the final line break; a header-only part also carries the note when truncated.
        oversizedHeader = length - newLine + (rows.Count == 0 ? finalPartSuffix : 0) > maxChars;
        int index = start;
        while (index < rows.Count) {
            IReadOnlyList<string> row = rows[index];
            int rowLength = 1 + newLine;
            for (int column = 0; column < columns.Count; column++) {
                rowLength += EscapedLength(column < row.Count ? row[column] : string.Empty) + 3;
            }
            int needed = length + rowLength + (index == rows.Count - 1 ? finalPartSuffix : 0);
            if (index > start && needed > maxChars) break;
            if (index == start && needed > maxChars) oversizedRow = true;
            length += rowLength;
            index++;
        }
        return index;
    }

    private const string TruncationNote = "<!-- truncated -->";

    private static int EscapedLength(string? value) {
        if (string.IsNullOrEmpty(value)) return 0;
        int length = value!.Length;
        for (int index = 0; index < value.Length; index++) {
            if (value[index] == '|') length++;
            else if (value[index] == (char)13 && index + 1 < value.Length && value[index + 1] == (char)10) { length--; index++; }
        }
        return length;
    }

    private static string ToCellString(object? value, string fallback, IFormatProvider? display) {
        if (value == null) return fallback;
        if (display != null) {
            if (value is double number) return OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.FormatGeneralValue(number, display);
            // NumericAsDecimal reads numbers as decimal; they display the same way.
            if (value is decimal amount) return OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.FormatGeneralValue((double)amount, display);
            if (value is bool flag) return flag ? "TRUE" : "FALSE";
        }
        if (value is DateTime dt) return dt.ToString("o", CultureInfo.InvariantCulture);
        if (value is DateTimeOffset dto) return dto.ToString("o", CultureInfo.InvariantCulture);
        if (value is double or float) return OfficeIMO.OfficeRoundTripNumberText.FormatObject(value, CultureInfo.InvariantCulture) ?? fallback;
        if (value is IFormattable f) return f.ToString(null, CultureInfo.InvariantCulture) ?? fallback;
        return value.ToString() ?? fallback;
    }

    private static string RenderPlainTable(ExcelExtractTable table) {
        // Simple human-readable fallback.
        var sb = new StringBuilder();
        sb.AppendLine(table.Title ?? "Table");
        sb.AppendLine(string.Join("\t", table.Columns));
        foreach (var row in table.Rows) sb.AppendLine(string.Join("\t", row));
        if (table.Truncated) sb.AppendLine("[truncated]");
        return sb.ToString().TrimEnd();
    }

    private static string RenderMarkdownTable(ExcelExtractTable table) {
        static string Esc(string s) => (s ?? string.Empty).Replace("\r\n", " ").Replace('\n', ' ').Replace('\r', ' ').Replace("|", "\\|");

        var sb = new StringBuilder();
        if (!string.IsNullOrWhiteSpace(table.Title)) {
            sb.Append("### ").AppendLine(table.Title);
            sb.AppendLine();
        }

        sb.Append('|');
        foreach (var h in table.Columns) sb.Append(' ').Append(Esc(h)).Append(" |");
        sb.AppendLine();

        sb.Append('|');
        for (int i = 0; i < table.Columns.Count; i++) sb.Append(" --- |");
        sb.AppendLine();

        foreach (var row in table.Rows) {
            sb.Append('|');
            for (int i = 0; i < table.Columns.Count; i++) {
                var cell = (i < row.Count ? row[i] : string.Empty) ?? string.Empty;
                sb.Append(' ').Append(Esc(cell)).Append(" |");
            }
            sb.AppendLine();
        }

        if (table.Truncated) {
            sb.AppendLine();
            sb.AppendLine(TruncationNote);
        }

        return sb.ToString().TrimEnd();
    }

    private static string BuildStableId(string kind, string? path, string sheet, int chunkIndex, int startRow) {
        var safe = string.IsNullOrWhiteSpace(path) ? "memory" : System.IO.Path.GetFileName(path!.Trim());
        var s = sheet.Trim().Replace(' ', '_');
        return $"{kind}:{safe}:{s}:c{chunkIndex}:r{startRow}";
    }
}
