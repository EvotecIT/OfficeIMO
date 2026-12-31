using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Reader.OpenDocument;

internal static partial class OpenDocumentReaderAdapter {
    private static IEnumerable<ReaderChunk> ReadSpreadsheet(OdsDocument document, string sourceName, ReaderOptions options, ReaderOpenDocumentOptions formatOptions, ProjectionBudget budget,
        CancellationToken cancellationToken) {
        int blockIndex = 0;
        OdsUsedRange? requested = ParseRequestedRange(formatOptions);
        var readMasters = new HashSet<XElement>();
        foreach (OdsSheet sheet in SelectSheets(document, formatOptions)) {
            cancellationToken.ThrowIfCancellationRequested();
            OdsUsedRange? used = sheet.UsedRange;
            if (used.HasValue) {
                yield return BuildSheetChunk(sheet, requested ?? used.Value, sourceName, blockIndex, options, formatOptions, budget, cancellationToken);
                blockIndex++;
            }
            ReaderChunk? outside = ReadTextOutsideCells(document, sheet, requested, readMasters, sourceName, blockIndex, options, budget, cancellationToken);
            if (outside == null) continue;
            yield return outside;
            blockIndex++;
        }
    }

    private static IEnumerable<OdsSheet> SelectSheets(OdsDocument document, ReaderOpenDocumentOptions formatOptions) =>
        string.IsNullOrWhiteSpace(formatOptions.SheetName) ? document.Sheets
            : document.Sheets.Where(sheet => string.Equals(sheet.Name, formatOptions.SheetName, StringComparison.Ordinal));

    private static OdsUsedRange? ParseRequestedRange(ReaderOpenDocumentOptions formatOptions) {
        if (string.IsNullOrWhiteSpace(formatOptions.A1Range)) return null;
        (int firstRow, int firstColumn, int lastRow, int lastColumn) = ParseA1Range(formatOptions.A1Range!);
        return new OdsUsedRange(firstRow - 1L, firstColumn - 1L, lastRow - 1L, lastColumn - 1L);
    }

    /// <summary>Lists the links in the text of the selected cells.</summary>
    private static void ProjectSheetLinks(OdsDocument document, string path, ReaderOpenDocumentOptions formatOptions,
        OpenDocumentRichResources resources, CancellationToken token) {
        OdsUsedRange? requested = ParseRequestedRange(formatOptions);
        foreach (OdsSheet sheet in SelectSheets(document, formatOptions)) {
            foreach ((long row, long column, string href, string text) in sheet.ReadHyperlinks(requested)) {
                token.ThrowIfCancellationRequested();
                var location = new ReaderLocation { Path = path, Sheet = sheet.Name, A1Range = ToA1(row, column), SourceBlockKind = "hyperlink" };
                if (resources.TryAddLink(href, text, location)) continue;
                // The cells themselves are read, so a sheet with more links than the limit is not refused.
                resources.AddDiagnostic("ODF_LINKS_TRUNCATED", "Further links were left out because of OpenDocument.MaxLinks or OpenDocument.MaxLinkCharacters.", location);
                return;
            }
        }
    }

    /// <summary>Longer stretches of blank rows are left out, so one value far down a sheet does not surround it with empty text.</summary>
    private const int MaxBlankRows = 100;

    private static ReaderChunk BuildSheetChunk(OdsSheet sheet, OdsUsedRange range, string sourceName, int blockIndex,
        ReaderOptions options, ReaderOpenDocumentOptions formatOptions, ProjectionBudget budget, CancellationToken cancellationToken) {
        long sourceColumns = range.ColumnCount;
        // One value far to the right must not use up the cells of the rows below, so a wide sheet that does not fit loses columns first.
        long columnLimit = Math.Min(sourceColumns, formatOptions.SheetColumns);
        if (columnLimit > MaxTableColumns) {
            long keptRows = CountKeptRows(sheet, range, Math.Min(options.MaxTableRows, budget.RemainingSheetCells / MaxTableColumns), cancellationToken);
            columnLimit = Math.Min(columnLimit, Math.Max(MaxTableColumns, budget.RemainingSheetCells / Math.Max(1, keptRows)));
            // The header row of every sheet costs memory too, also on sheets without data.
            budget.TakeWideSheetHeader((int)columnLimit - MaxTableColumns);
        }
        int columnCount = (int)columnLimit;
        long headerRow = range.FirstRow;
        long withoutResult = 0;
        string ReadCell(long row, int columnOffset) {
            string text = sheet.ReadText(row, range.FirstColumn + columnOffset, out bool formulaWithoutResult);
            if (formulaWithoutResult) withoutResult++;
            return budget.Read(text);
        }
        string[]? headers = formatOptions.HasHeaderRow ? Enumerable.Range(0, columnCount).Select(index => ReadCell(headerRow, index)).ToArray() : null;
        string[] columns = Enumerable.Range(0, columnCount).Select(index =>
            headers == null || headers[index].Length == 0 ? "Column " + (index + 1).ToString(CultureInfo.InvariantCulture) : headers[index]).ToArray();
        long dataStart = checked(range.FirstRow + (formatOptions.HasHeaderRow ? 1 : 0));
        long availableDataRows = Math.Max(0, checked(range.LastRow - dataStart + 1));
        long dataEnd = dataStart + availableDataRows;
        long blankRows = 0;
        bool rowLimitReached = false;
        bool cellLimitReached = false;
        var rows = new List<IReadOnlyList<string>>();
        // Long blank stretches are left out, so the position of a row in the table is not its distance from the first one.
        int headerRows = headers == null ? 0 : 1;
        var sheetRows = new List<long>();
        if (headers != null) sheetRows.Add(headerRow);
        for (long row = dataStart, nextRun = dataStart; row < dataEnd; row++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (row >= nextRun) {
                long run = Math.Min(sheet.CountRowRun(row, out bool blank), dataEnd - row);
                nextRun = row + run;
                if (blank && run > MaxBlankRows) {
                    blankRows += run;
                    row = nextRun - 1;
                    continue;
                }
            }
            rowLimitReached = rows.Count >= options.MaxTableRows;
            cellLimitReached = !rowLimitReached && !budget.TryTakeSheetRow(columnCount);
            if (rowLimitReached || cellLimitReached) break;
            var cells = new string[columnCount];
            for (int column = 0; column < columnCount; column++) cells[column] = ReadCell(row, column);
            sheetRows.Add(row);
            rows.Add(cells);
        }
        IReadOnlyList<ReaderTableMergedCell> mergedCells = Array.Empty<ReaderTableMergedCell>();
        if (options.Projection != ReaderProjection.Text) {
            var spans = new List<(int Row, int Column, int RowSpan, int ColumnSpan)>();
            foreach ((long row, long column, long rowSpan, long columnSpan) in sheet.ReadMergedCells(range)) {
                cancellationToken.ThrowIfCancellationRequested();
                int tableRow = sheetRows.BinarySearch(row);
                if (tableRow < 0 || column - range.FirstColumn >= columnCount) continue;
                int end = sheetRows.BinarySearch(rowSpan > long.MaxValue - row ? long.MaxValue : row + rowSpan);
                spans.Add((tableRow, (int)(column - range.FirstColumn), (end < 0 ? ~end : end) - tableRow, (int)Math.Min(columnSpan, columnCount)));
            }
            mergedCells = ReaderTableMergedCells.Create(spans, headerRows, columns, rows);
        }
        string a1Range = ToA1(range.FirstRow, range.FirstColumn) + ":" + ToA1(range.LastRow, range.LastColumn);
        var location = new ReaderLocation {
            Path = sourceName, BlockIndex = blockIndex, SourceBlockIndex = blockIndex, SourceBlockKind = "sheet",
            Sheet = sheet.Name, A1Range = a1Range
        };
        var table = new ReaderTable {
            Title = sheet.Name, Kind = "ods-sheet", Columns = columns, Rows = rows, MergedCells = mergedCells,
            GeneratedColumns = ReaderTable.FindGeneratedColumns(columns, index => headers != null && headers[index].Length > 0),
            TotalRowCount = checked((int)Math.Min(availableDataRows, int.MaxValue)),
            Truncated = rowLimitReached || cellLimitReached || sourceColumns > columnCount,
            Location = location
        };
        var warnings = new List<string>();
        if (cellLimitReached) warnings.Add("Sheet rows were truncated to " + formatOptions.SheetCells.ToString("N0", CultureInfo.InvariantCulture) + " cells for bounded extraction.");
        if (rowLimitReached) warnings.Add("Sheet rows were truncated due to MaxTableRows.");
        if (withoutResult > 0) warnings.Add(withoutResult.ToString("N0", CultureInfo.InvariantCulture) + " formula(s) were saved without a result, so their cells show the formula.");
        if (blankRows > 0) warnings.Add(blankRows.ToString("N0", CultureInfo.InvariantCulture) + " rows in long blank stretches of the sheet were left out.");
        if (sourceColumns > columnCount) warnings.Add("Sheet columns were truncated to " + columnCount.ToString(CultureInfo.InvariantCulture) + " columns for bounded extraction.");
        // The first row names the columns and is part of what the sheet says, unless it has no text.
        IEnumerable<IReadOnlyList<string>> textRows = headers != null && headers.Any(static header => header.Length > 0)
            ? new IReadOnlyList<string>[] { headers }.Concat(rows) : rows;
        return new ReaderChunk {
            Id = BuildId(sourceName, "sheet", blockIndex), Kind = ReaderInputKind.OpenDocument,
            Location = location,
            Text = string.Join(Environment.NewLine, textRows.Select(row => string.Join("\t", row))),
            Markdown = options.Projection == ReaderProjection.TextAndMetadata ? null : BuildTableMarkdown(columns, rows), Tables = new[] { table },
            Warnings = warnings.Count == 0 ? null : warnings
        };
    }

    /// <summary>Counts the header and the rows that extraction keeps, without long blank stretches, up to a maximum of rows below the header.</summary>
    private static long CountKeptRows(OdsSheet sheet, OdsUsedRange range, long maximum, CancellationToken cancellationToken) {
        long kept = 0;
        for (long row = range.FirstRow; row <= range.LastRow && kept <= maximum;) {
            cancellationToken.ThrowIfCancellationRequested();
            long run = Math.Min(sheet.CountRowRun(row, out bool blank), range.LastRow - row + 1);
            if (!blank || run <= MaxBlankRows) kept += run;
            row += run;
        }
        return Math.Min(kept, maximum + 1);
    }

    internal static string ToA1(long row, long column) {
        long value = checked(column + 1);
        var letters = new StringBuilder();
        while (value > 0) {
            value--;
            letters.Insert(0, (char)('A' + value % 26));
            value /= 26;
        }
        return letters + checked(row + 1).ToString(CultureInfo.InvariantCulture);
    }

    internal static (int FirstRow, int FirstColumn, int LastRow, int LastColumn) ParseA1Range(string value) {
        if (!SpreadsheetRangeReference.TryParse(value, SpreadsheetAddressDialect.UnboundedA1, out SpreadsheetRangeReference? reference)
            || !reference!.Start.IsCell
            || reference.Start.SheetName != null
            || (reference.End != null && (!reference.End.IsCell || reference.End.SheetName != null))
            || reference.Start.Row > int.MaxValue
            || reference.End?.Row > int.MaxValue) {
            throw new FormatException("The ODS range must use unqualified A1 or A1:B2 cell notation.");
        }
        SpreadsheetCellReference last = reference.End ?? reference.Start;
        int firstRow = checked((int)reference.Start.Row!.Value);
        int firstColumn = reference.Start.Column!.Value;
        int lastRow = checked((int)last.Row!.Value);
        int lastColumn = last.Column!.Value;
        if (lastRow < firstRow || lastColumn < firstColumn) {
            throw new FormatException("The ODS range end must not precede its start.");
        }
        return (firstRow, firstColumn, lastRow, lastColumn);
    }
}
