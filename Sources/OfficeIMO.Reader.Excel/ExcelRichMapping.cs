using OfficeIMO.Excel;
using System.Globalization;

namespace OfficeIMO.Reader.Excel;

internal static class ExcelRichMapping {
    internal static OfficeDocumentReadResult Apply(
        ExcelWorkbookInfo snapshot,
        ReaderOptions readerOptions,
        ReaderExcelOptions options,
        OfficeDocumentReadResult result,
        ExcelCellDisplayText? display = null,
        ISet<string>? unreadSheets = null) {
        result.Source.Title = snapshot.Title;
        result.Source.Author = snapshot.Author;
        result.Source.Subject = snapshot.Subject;
        result.Source.Keywords = snapshot.Keywords;

        var selectedSheets = new HashSet<string>(
            result.Pages
                .Where(static page => !string.IsNullOrWhiteSpace(page.Name))
                .Select(static page => page.Name!),
            StringComparer.Ordinal);
        if (selectedSheets.Count == 0 && !string.IsNullOrWhiteSpace(options.SheetName)) {
            selectedSheets.Add(options.SheetName!.Trim());
        }

        ExcelWorksheetInfo[] worksheets = snapshot.Worksheets
            .Where(sheet => selectedSheets.Count == 0 || selectedSheets.Contains(sheet.Name))
            .ToArray();
        ExcelRangeSelection? selectedRange = ParseExcelRangeSelection(options.A1Range);
        OfficeDocumentLink[] links = BuildExcelLinks(worksheets, result.Source.Path, selectedRange).ToArray();
        // The rows of a worksheet over the cell limit stay out, also those of its tables.
        ExcelWorksheetInfo[] readSheets = unreadSheets is { Count: > 0 } ? worksheets.Where(sheet => !unreadSheets.Contains(sheet.Name)).ToArray() : worksheets;
        ReaderTable[] ownerTables = BuildExcelOwnerTables(readSheets, result.Source.Path, readerOptions.MaxTableRows, selectedRange, display).ToArray();
        IReadOnlyList<ReaderTable> tables = MergeExcelTables(ownerTables, result.Tables);
        AttachOwnerTablesToSheetText(result.Chunks, ownerTables);
        IReadOnlyList<OfficeDocumentPage> pages = BuildExcelPages(result.Pages, result.Blocks, tables, result.Assets, links);

        int formulaCount = worksheets.Sum(sheet => sheet.Cells.Count(cell => IsCellSelected(cell, selectedRange) && !string.IsNullOrWhiteSpace(cell.Formula)));
        int commentCount = worksheets.Sum(sheet => sheet.Cells.Count(cell => IsCellSelected(cell, selectedRange) && (cell.Comment != null || cell.ThreadedComment != null)));
        var metadata = new List<OfficeDocumentMetadataEntry> {
            DocumentReaderEngine.BuildCountMetadataEntry("excel-named-range-count", "excel.structure", "NamedRangeCount", snapshot.NamedRanges.Count),
            DocumentReaderEngine.BuildCountMetadataEntry("excel-formula-count", "excel.structure", "FormulaCount", formulaCount),
            DocumentReaderEngine.BuildCountMetadataEntry("excel-comment-count", "excel.structure", "CommentCount", commentCount)
        };
        if (!string.IsNullOrWhiteSpace(snapshot.ActiveWorksheetName)) {
            metadata.Add(new OfficeDocumentMetadataEntry {
                Id = "excel-active-worksheet",
                Category = "excel.workbook",
                Name = "ActiveWorksheet",
                Value = snapshot.ActiveWorksheetName,
                ValueType = "string"
            });
        }

        int withoutResult = worksheets.Sum(sheet => sheet.Cells.Count(cell => IsCellSelected(cell, selectedRange)
            && !string.IsNullOrWhiteSpace(cell.Formula) && !cell.HasStoredValue));
        if (withoutResult > 0) {
            result.Diagnostics = result.Diagnostics.Append(DocumentReaderEngine.BuildWarningDiagnostic(
                withoutResult.ToString(CultureInfo.InvariantCulture) + " formula(s) were saved without a result, so their cells hold no value.",
                new ReaderLocation { Path = result.Source.Path })).ToArray();
        }

        int unknownTargets = worksheets.Sum(sheet => sheet.Cells.Count(cell => cell.Hyperlink == null && cell.FormulaHyperlink == null
            && cell.Formula?.IndexOf("HYPERLINK(", StringComparison.OrdinalIgnoreCase) >= 0 && IsCellSelected(cell, selectedRange)));
        if (unknownTargets > 0) {
            result.Diagnostics = result.Diagnostics.Append(DocumentReaderEngine.BuildWarningDiagnostic(
                unknownTargets.ToString(CultureInfo.InvariantCulture) + " HYPERLINK formula(s) have a target that is only known after a calculation, so their links are not listed.",
                new ReaderLocation { Path = result.Source.Path })).ToArray();
        }

        return DocumentReaderEngine.EnrichDocumentResult(
            result,
            new[] { "officeimo.excel.inspection-snapshot", "officeimo.reader.excel.rich-v5" },
            result.Blocks,
            tables,
            links,
            result.Visuals,
            pages,
            metadata);
    }

    private static IReadOnlyList<ReaderTable> MergeExcelTables(
        IReadOnlyList<ReaderTable> ownerTables,
        IReadOnlyList<ReaderTable> genericTables) {
        if (ownerTables.Count == 0) return genericTables;
        return ownerTables
            .Concat(genericTables.Where(generic => !ownerTables.Any(owner => ExcelTableRangesOverlap(owner, generic))))
            .ToArray();
    }

    /// <summary>
    /// A workbook table inside a complete sheet grid already appears in that grid's chunk text. Listing it among
    /// the chunk's tables records that, so plain text does not repeat the table after the grid.
    /// </summary>
    private static void AttachOwnerTablesToSheetText(IReadOnlyList<ReaderChunk>? chunks, IReadOnlyList<ReaderTable> ownerTables) {
        if (chunks == null || ownerTables.Count == 0) return;
        foreach (ReaderTable owner in ownerTables) {
            ExcelRangeSelection? ownerRange = ParseExcelRangeSelection(owner.Location?.A1Range);
            if (ownerRange is not ExcelRangeSelection range) continue;
            ReaderChunk? first = null;
            int nextRow = range.StartRow;
            // Rows missing between two grids, or after the last one, are blank unless a row limit cut the grid before them.
            bool cut = false;
            foreach (ReaderChunk chunk in chunks) {
                if (chunk.Tables == null || string.IsNullOrEmpty(chunk.Text)) continue;
                foreach (ReaderTable grid in chunk.Tables) {
                    if (grid.Kind == "excel-table" ||
                        !string.Equals(grid.Location?.Sheet, owner.Location?.Sheet, StringComparison.Ordinal)
                        || ParseExcelRangeSelection(grid.Location?.A1Range) is not ExcelRangeSelection coverage
                        || coverage.StartColumn > range.StartColumn || coverage.EndColumn < range.EndColumn
                        || coverage.StartRow > range.EndRow) continue;
                    if (coverage.EndRow < nextRow) {
                        cut = grid.Truncated;
                        continue;
                    }
                    if (cut && coverage.StartRow > nextRow) break;
                    first ??= chunk;
                    nextRow = coverage.EndRow + 1;
                    cut = grid.Truncated;
                    break;
                }
                if (nextRow > range.EndRow) break;
            }
            if (first == null || cut && nextRow <= range.EndRow) continue;
            first.Tables = first.Tables!.Concat(new[] { owner }).ToArray();
        }
    }

    private static bool ExcelTableRangesOverlap(ReaderTable first, ReaderTable second) {
        if (!string.Equals(first.Location?.Sheet, second.Location?.Sheet, StringComparison.Ordinal)
            || string.IsNullOrWhiteSpace(first.Location?.A1Range)
            || string.IsNullOrWhiteSpace(second.Location?.A1Range)) {
            return false;
        }

        ExcelRangeSelection? firstRange = ParseExcelRangeSelection(first.Location!.A1Range);
        ExcelRangeSelection? secondRange = ParseExcelRangeSelection(second.Location!.A1Range);
        return firstRange.HasValue
            && secondRange.HasValue
            && firstRange.Value.StartRow <= secondRange.Value.EndRow
            && secondRange.Value.StartRow <= firstRange.Value.EndRow
            && firstRange.Value.StartColumn <= secondRange.Value.EndColumn
            && secondRange.Value.StartColumn <= firstRange.Value.EndColumn;
    }

    private static IEnumerable<OfficeDocumentLink> BuildExcelLinks(
        IReadOnlyList<ExcelWorksheetInfo> worksheets,
        string? sourcePath,
        ExcelRangeSelection? selectedRange) {
        int linkIndex = 0;
        foreach (ExcelWorksheetInfo sheet in worksheets) {
            foreach (ExcelCellInfo cell in sheet.Cells) {
                if (!IsCellSelected(cell, selectedRange)) continue;
                ExcelHyperlinkInfo? hyperlink = cell.Hyperlink ?? cell.FormulaHyperlink;
                if (hyperlink == null || string.IsNullOrWhiteSpace(hyperlink.Target)) continue;
                string a1 = ExcelA1.CellReference(cell.Row, cell.Column);
                yield return new OfficeDocumentLink {
                    Id = "excel-link-" + linkIndex.ToString("D4", CultureInfo.InvariantCulture),
                    Kind = hyperlink.IsExternal ? "uri" : "internal",
                    Uri = hyperlink.IsExternal ? hyperlink.Target : null,
                    DestinationName = hyperlink.IsExternal ? null : hyperlink.Target,
                    Text = hyperlink.Tooltip ?? OfficeIMO.OfficeRoundTripNumberText.FormatObject(cell.Value, CultureInfo.InvariantCulture),
                    Location = new ReaderLocation {
                        Path = sourcePath,
                        Sheet = sheet.Name,
                        A1Range = a1,
                        SourceBlockKind = "hyperlink",
                        BlockAnchor = "excel-" + SanitizeAnchor(sheet.Name) + "-" + a1.ToLowerInvariant() + "-link"
                    }
                };
                linkIndex++;
            }
        }
    }

    private static IEnumerable<ReaderTable> BuildExcelOwnerTables(
        IReadOnlyList<ExcelWorksheetInfo> worksheets,
        string? sourcePath,
        int maxRows,
        ExcelRangeSelection? selectedRange,
        ExcelCellDisplayText? display) {
        int tableIndex = 0;
        int remainingCells = 4_000_000;
        foreach (ExcelWorksheetInfo sheet in worksheets) {
            Dictionary<(int Row, int Column), ExcelCellInfo> cells = sheet.Cells.ToDictionary(static cell => (cell.Row, cell.Column));
            foreach (ExcelTableInfo table in sheet.Tables) {
                ExcelRangeSelection tableRange = new ExcelRangeSelection(table.StartRow, table.StartColumn, table.EndRow, table.EndColumn);
                ExcelRangeSelection? projectedRange = IntersectExcelRanges(tableRange, selectedRange);
                if (!projectedRange.HasValue) continue;

                int startColumn = projectedRange.Value.StartColumn;
                int endColumn = projectedRange.Value.EndColumn;
                int columnCount = endColumn - startColumn + 1;
                IReadOnlyList<string> columns = Enumerable.Range(0, columnCount)
                    .Select(index => {
                        int tableColumnIndex = startColumn + index - table.StartColumn;
                        return tableColumnIndex >= 0
                            && tableColumnIndex < table.Columns.Count
                            && !string.IsNullOrWhiteSpace(table.Columns[tableColumnIndex].Name)
                                ? table.Columns[tableColumnIndex].Name
                                : GetExcelCellText(cells, table.StartRow, startColumn + index, "Column " + (index + 1).ToString(CultureInfo.InvariantCulture), display);
                    })
                    .ToArray();
                int firstDataRow = Math.Max(projectedRange.Value.StartRow, table.StartRow + (table.HasHeaderRow ? 1 : 0));
                int lastDataRow = Math.Min(projectedRange.Value.EndRow, table.EndRow - (table.TotalsRowShown ? 1 : 0));
                int totalRows = Math.Max(0, lastDataRow - firstDataRow + 1);
                // A table range is only declared, so a small file can claim a full worksheet. Keep at most 100 blank rows at its end.
                int filledRows = (int)Math.Min(totalRows, (long)CountFilledRows(cells, firstDataRow, startColumn, lastDataRow, endColumn) + 100);
                int emittedRows = Math.Min(Math.Min(filledRows, Math.Max(1, maxRows)), remainingCells / columnCount);
                remainingCells -= emittedRows * columnCount;
                var rows = new List<IReadOnlyList<string>>(emittedRows);
                for (int row = firstDataRow; row < firstDataRow + emittedRows; row++) {
                    rows.Add(Enumerable.Range(0, columnCount)
                        .Select(index => GetExcelCellText(cells, row, startColumn + index, string.Empty, display))
                        .ToArray());
                }

                yield return new ReaderTable {
                    Title = table.Name,
                    Kind = "excel-table",
                    Location = new ReaderLocation {
                        Path = sourcePath,
                        Sheet = sheet.Name,
                        A1Range = projectedRange.Value.ToA1Range(),
                        SourceBlockKind = "table",
                        BlockAnchor = "excel-" + SanitizeAnchor(sheet.Name) + "-table-" + tableIndex.ToString("D4", CultureInfo.InvariantCulture),
                        TableIndex = tableIndex
                    },
                    Columns = columns,
                    ColumnProfiles = ReaderTableProfiler.CreateProfiles(columns, rows),
                    Rows = rows,
                    TotalRowCount = totalRows,
                    Truncated = emittedRows < filledRows
                };
                tableIndex++;
            }
        }
    }

    /// <summary>Counts the rows up to the last one with a value. Cells that only carry a style do not count.</summary>
    private static int CountFilledRows(Dictionary<(int Row, int Column), ExcelCellInfo> cells, int firstRow, int firstColumn, int lastRow, int lastColumn) {
        // Look through whichever is smaller, the range or the stored cells.
        if ((long)(lastRow - firstRow + 1) * (lastColumn - firstColumn + 1) <= cells.Count) {
            for (int row = lastRow; row >= firstRow; row--) {
                for (int column = firstColumn; column <= lastColumn; column++) {
                    if (cells.TryGetValue((row, column), out ExcelCellInfo? cell) && HasValue(cell)) return row - firstRow + 1;
                }
            }
            return 0;
        }
        int last = firstRow - 1;
        foreach (ExcelCellInfo cell in cells.Values) {
            if (cell.Row > last && cell.Row <= lastRow && cell.Column >= firstColumn && cell.Column <= lastColumn && HasValue(cell)) last = cell.Row;
        }
        return last - firstRow + 1;

        static bool HasValue(ExcelCellInfo cell) => cell.Value is not (null or "");
    }

    private static ExcelRangeSelection? ParseExcelRangeSelection(string? a1Range) {
        if (string.IsNullOrWhiteSpace(a1Range)
            || !ExcelA1.TryParseRange(a1Range!, out int startRow, out int startColumn, out int endRow, out int endColumn)) {
            return null;
        }
        return new ExcelRangeSelection(startRow, startColumn, endRow, endColumn);
    }

    private static ExcelRangeSelection? IntersectExcelRanges(ExcelRangeSelection range, ExcelRangeSelection? selection) {
        if (!selection.HasValue) return range;
        int startRow = Math.Max(range.StartRow, selection.Value.StartRow);
        int startColumn = Math.Max(range.StartColumn, selection.Value.StartColumn);
        int endRow = Math.Min(range.EndRow, selection.Value.EndRow);
        int endColumn = Math.Min(range.EndColumn, selection.Value.EndColumn);
        return startRow > endRow || startColumn > endColumn
            ? (ExcelRangeSelection?)null
            : new ExcelRangeSelection(startRow, startColumn, endRow, endColumn);
    }

    private static bool IsCellSelected(ExcelCellInfo cell, ExcelRangeSelection? selection) {
        return !selection.HasValue
            || (cell.Row >= selection.Value.StartRow
                && cell.Row <= selection.Value.EndRow
                && cell.Column >= selection.Value.StartColumn
                && cell.Column <= selection.Value.EndColumn);
    }

    private readonly struct ExcelRangeSelection : IEquatable<ExcelRangeSelection> {
        internal ExcelRangeSelection(int startRow, int startColumn, int endRow, int endColumn) {
            StartRow = startRow;
            StartColumn = startColumn;
            EndRow = endRow;
            EndColumn = endColumn;
        }

        internal int StartRow { get; }
        internal int StartColumn { get; }
        internal int EndRow { get; }
        internal int EndColumn { get; }

        internal string ToA1Range() {
            return ExcelA1.CellReference(StartRow, StartColumn) + ":" + ExcelA1.CellReference(EndRow, EndColumn);
        }

        public bool Equals(ExcelRangeSelection other) {
            return StartRow == other.StartRow
                && StartColumn == other.StartColumn
                && EndRow == other.EndRow
                && EndColumn == other.EndColumn;
        }

        public override bool Equals(object? obj) {
            return obj is ExcelRangeSelection other && Equals(other);
        }

        public override int GetHashCode() {
            unchecked {
                int hash = StartRow;
                hash = (hash * 397) ^ StartColumn;
                hash = (hash * 397) ^ EndRow;
                return (hash * 397) ^ EndColumn;
            }
        }
    }

    private static string GetExcelCellText(
        IReadOnlyDictionary<(int Row, int Column), ExcelCellInfo> cells,
        int row,
        int column,
        string fallback,
        ExcelCellDisplayText? display) {
        if (!cells.TryGetValue((row, column), out ExcelCellInfo? cell) || cell.Value == null) return fallback;
        if (display is { HasTextFormats: true } && cell.Value is string text && cell.StoredValueType is "s" or "str" or "inlineStr")
            return display.FormatText(text, cell.StyleIndex);
        string? value = display == null ? OfficeIMO.OfficeRoundTripNumberText.FormatObject(cell.Value, CultureInfo.InvariantCulture)
            : display.TryFormatRaw(cell.StoredValueType == "n", cell.StoredValueType == "d", cell.StoredValue, cell.StyleIndex, out string formatted)
                ? formatted
                : display.FormatUnstyled(cell.Value) ?? OfficeIMO.OfficeRoundTripNumberText.FormatObject(cell.Value, CultureInfo.InvariantCulture);
        return string.IsNullOrWhiteSpace(value) ? fallback : value!;
    }

    private static IReadOnlyList<OfficeDocumentPage> BuildExcelPages(
        IReadOnlyList<OfficeDocumentPage> existingPages,
        IReadOnlyList<OfficeDocumentBlock> blocks,
        IReadOnlyList<ReaderTable> tables,
        IReadOnlyList<OfficeDocumentAsset> assets,
        IReadOnlyList<OfficeDocumentLink> links) {
        foreach (OfficeDocumentPage page in existingPages) {
            string? sheet = page.Name ?? page.Location.Sheet;
            page.Blocks = blocks.Where(block => string.Equals(block.Location.Sheet, sheet, StringComparison.Ordinal)).ToArray();
            page.Tables = tables.Where(table => string.Equals(table.Location?.Sheet, sheet, StringComparison.Ordinal)).ToArray();
            page.Assets = assets.Where(asset => string.Equals(asset.Location.Sheet, sheet, StringComparison.Ordinal)).ToArray();
            page.Links = links.Where(link => string.Equals(link.Location.Sheet, sheet, StringComparison.Ordinal)).ToArray();
        }
        return existingPages;
    }

    private static string SanitizeAnchor(string value) {
        if (string.IsNullOrWhiteSpace(value)) return "item";
        var chars = value.Trim().ToLowerInvariant().Select(static ch => char.IsLetterOrDigit(ch) ? ch : '-').ToArray();
        return new string(chars).Trim('-');
    }
}
