using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Reader.OpenDocument;

internal static partial class OpenDocumentReaderAdapter {
    private static IEnumerable<ReaderChunk> ReadSpreadsheet(OdsDocument document, string sourceName, ReaderOptions options, ReaderOpenDocumentOptions formatOptions, ProjectionBudget budget,
        CancellationToken cancellationToken) {
        int blockIndex = 0;
        IEnumerable<OdsSheet> selected = document.Sheets;
        if (!string.IsNullOrWhiteSpace(formatOptions.SheetName)) {
            selected = selected.Where(sheet => string.Equals(sheet.Name, formatOptions.SheetName, StringComparison.Ordinal));
        }
        OdsUsedRange? requested = null;
        if (!string.IsNullOrWhiteSpace(formatOptions.A1Range)) {
            (int firstRow, int firstColumn, int lastRow, int lastColumn) = ParseA1Range(formatOptions.A1Range!);
            requested = new OdsUsedRange(firstRow - 1L, firstColumn - 1L, lastRow - 1L, lastColumn - 1L);
        }
        var readMasters = new HashSet<XElement>();
        foreach (OdsSheet sheet in selected) {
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

    /// <summary>Longer stretches of blank rows are left out, so one value far down a sheet does not surround it with empty text.</summary>
    private const int MaxBlankRows = 100;

    private static ReaderChunk BuildSheetChunk(OdsSheet sheet, OdsUsedRange range, string sourceName, int blockIndex,
        ReaderOptions options, ReaderOpenDocumentOptions formatOptions, ProjectionBudget budget, CancellationToken cancellationToken) {
        long sourceColumns = range.ColumnCount;
        int columnCount = (int)Math.Min(sourceColumns, MaxTableColumns);
        long headerRow = range.FirstRow;
        string[] columns = Enumerable.Range(0, columnCount).Select(index => {
            string value = formatOptions.HasHeaderRow ? budget.Read(sheet.GetValue(headerRow, range.FirstColumn + index).ToString()) : string.Empty;
            return value.Length == 0 ? "Column " + (index + 1).ToString(CultureInfo.InvariantCulture) : value;
        }).ToArray();
        long dataStart = checked(range.FirstRow + (formatOptions.HasHeaderRow ? 1 : 0));
        long availableDataRows = Math.Max(0, checked(range.LastRow - dataStart + 1));
        long dataEnd = dataStart + availableDataRows;
        long blankRows = 0;
        bool rowLimitReached = false;
        bool cellLimitReached = false;
        var rows = new List<IReadOnlyList<string>>();
        for (long row = dataStart, nextFilled = dataStart; row < dataEnd; row++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (row >= nextFilled) {
                long blank = Math.Min(sheet.CountBlankRows(row), dataEnd - row);
                nextFilled = row + Math.Max(1, blank);
                if (blank > MaxBlankRows) {
                    blankRows += blank;
                    row = nextFilled - 1;
                    continue;
                }
            }
            rowLimitReached = rows.Count >= options.MaxTableRows;
            cellLimitReached = !rowLimitReached && !budget.TryTakeSheetRow(columnCount);
            if (rowLimitReached || cellLimitReached) break;
            rows.Add(Enumerable.Range(0, columnCount)
                .Select(columnOffset => budget.Read(sheet.GetValue(row, range.FirstColumn + columnOffset).ToString())).ToArray());
        }
        string a1Range = ToA1(range.FirstRow, range.FirstColumn) + ":" + ToA1(range.LastRow, range.LastColumn);
        var location = new ReaderLocation {
            Path = sourceName, BlockIndex = blockIndex, SourceBlockIndex = blockIndex, SourceBlockKind = "sheet",
            Sheet = sheet.Name, A1Range = a1Range
        };
        var table = new ReaderTable {
            Title = sheet.Name, Kind = "ods-sheet", Columns = columns, Rows = rows,
            TotalRowCount = checked((int)Math.Min(availableDataRows, int.MaxValue)),
            Truncated = rowLimitReached || cellLimitReached || sourceColumns > MaxTableColumns,
            Location = location
        };
        var warnings = new List<string>();
        if (cellLimitReached) warnings.Add("Sheet rows were truncated to 4,000,000 cells for bounded extraction.");
        if (rowLimitReached) warnings.Add("Sheet rows were truncated due to MaxTableRows.");
        if (blankRows > 0) warnings.Add(blankRows.ToString("N0", CultureInfo.InvariantCulture) + " rows in long blank stretches of the sheet were left out.");
        if (sourceColumns > MaxTableColumns) warnings.Add("Sheet columns were truncated to 256 columns for bounded extraction.");
        return new ReaderChunk {
            Id = BuildId(sourceName, "sheet", blockIndex), Kind = ReaderInputKind.OpenDocument,
            Location = location,
            Text = string.Join(Environment.NewLine, rows.Select(row => string.Join("\t", row))),
            Markdown = options.Projection == ReaderProjection.TextAndMetadata ? null : BuildTableMarkdown(columns, rows), Tables = new[] { table },
            Warnings = warnings.Count == 0 ? null : warnings
        };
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
