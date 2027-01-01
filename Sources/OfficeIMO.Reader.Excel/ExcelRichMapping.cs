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
        // The rows that the cell limit cut from a worksheet stay out, also those of its tables.
        ExcelWorksheetInfo[] readSheets = unreadSheets is { Count: > 0 } ? worksheets.Where(sheet => !unreadSheets.Contains(sheet.Name)).ToArray() : worksheets;
        var tableWarnings = new List<string>();
        var unlistedTables = new List<(string Sheet, ExcelRangeSelection Range)>();
        IReadOnlyList<ReaderTable> ownerTables = BuildExcelOwnerTables(readSheets, result.Source.Path, Math.Max(1, readerOptions.MaxTableRows), options.MaxProjectedCells,
            selectedRange, display, tableWarnings, unlistedTables);
        if (tableWarnings.Count > 0) {
            result.Diagnostics = result.Diagnostics.Concat(tableWarnings.Select(message =>
                DocumentReaderEngine.BuildWarningDiagnostic(message, new ReaderLocation { Path = result.Source.Path }))).ToArray();
        }
        IReadOnlyList<ReaderTable> tables = MergeExcelTables(ownerTables, result.Tables, unlistedTables);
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
            && IsCellSelected(cell, selectedRange) && CallsHyperlink(cell.Formula)));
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

    /// <summary>Whether a formula calls HYPERLINK; the word can also be part of a text or of another name.</summary>
    private static bool CallsHyperlink(string? formula) =>
        formula != null && formula.IndexOf("HYPERLINK", StringComparison.OrdinalIgnoreCase) >= 0
        && ExcelFormulaSyntaxTree.Parse(formula).Nodes.OfType<ExcelFormulaFunctionSyntax>()
            .Any(static call => string.Equals(call.Name, "HYPERLINK", StringComparison.OrdinalIgnoreCase));

    private static IReadOnlyList<ReaderTable> MergeExcelTables(
        IReadOnlyList<ReaderTable> ownerTables,
        IReadOnlyList<ReaderTable> genericTables,
        IReadOnlyList<(string Sheet, ExcelRangeSelection Range)> unlistedTables) {
        if (ownerTables.Count == 0) return genericTables;
        // A worksheet table that also holds the rows of a workbook table without room of its own is the only one to list them.
        return ownerTables
            .Concat(genericTables.Where(generic => !ownerTables.Any(owner => ExcelTableRangesOverlap(owner, generic)) || unlistedTables.Any(unlisted =>
                string.Equals(unlisted.Sheet, generic.Location?.Sheet, StringComparison.Ordinal)
                && ParseExcelRangeSelection(generic.Location?.A1Range) is ExcelRangeSelection range && IntersectExcelRanges(range, unlisted.Range) != null)))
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
            int lastCutRow = 0;
            foreach (ReaderChunk chunk in chunks) {
                if (chunk.Tables == null || string.IsNullOrEmpty(chunk.Text)) continue;
                foreach (ReaderTable grid in chunk.Tables) {
                    if (grid.Kind == "excel-table" ||
                        !string.Equals(grid.Location?.Sheet, owner.Location?.Sheet, StringComparison.Ordinal)
                        || ParseExcelRangeSelection(grid.Location?.A1Range) is not ExcelRangeSelection coverage
                        || coverage.StartColumn > range.StartColumn || coverage.EndColumn < range.EndColumn
                        || coverage.StartRow > range.EndRow) continue;
                    int cutRow = grid.Truncated ? coverage.EndRow + Math.Max(1, grid.TotalRowCount - grid.Rows.Count) : 0;
                    if (coverage.EndRow < nextRow) {
                        lastCutRow = cutRow;
                        continue;
                    }
                    if (lastCutRow >= nextRow && coverage.StartRow > nextRow) break;
                    first ??= chunk;
                    nextRow = coverage.EndRow + 1;
                    lastCutRow = cutRow;
                    break;
                }
                if (nextRow > range.EndRow) break;
            }
            if (first == null || lastCutRow >= nextRow && nextRow <= range.EndRow) continue;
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

    /// <summary>
    /// Builds the workbook tables of the worksheets that were read. Together they take at most the cell limit, and like the
    /// worksheet they leave out long stretches of blank rows. Every row with a value that is missing is reported.
    /// </summary>
    private static IReadOnlyList<ReaderTable> BuildExcelOwnerTables(
        IReadOnlyList<ExcelWorksheetInfo> worksheets,
        string? sourcePath,
        int maxRows,
        long maxCells,
        ExcelRangeSelection? selectedRange,
        ExcelCellDisplayText? display,
        List<string> warnings,
        List<(string Sheet, ExcelRangeSelection Range)> unlistedTables) {
        long remainingCells = maxCells;
        var plans = new List<OwnerTablePlan>();
        foreach (ExcelWorksheetInfo sheet in worksheets) {
            if (sheet.Tables.Count == 0) continue;
            Dictionary<(int Row, int Column), ExcelCellInfo> cells = sheet.Cells.ToDictionary(static cell => (cell.Row, cell.Column));
            IReadOnlyList<ExcelContentRows.Run>? contentRuns = null;
            foreach (ExcelTableInfo table in sheet.Tables) {
                ExcelRangeSelection tableRange = new ExcelRangeSelection(table.StartRow, table.StartColumn, table.EndRow, table.EndColumn);
                if (IntersectExcelRanges(tableRange, selectedRange) is not ExcelRangeSelection range) continue;

                int columnCount = range.EndColumn - range.StartColumn + 1;
                int firstDataRow = Math.Max(range.StartRow, table.StartRow + (table.HasHeaderRow ? 1 : 0));
                int lastDataRow = Math.Min(range.EndRow, table.EndRow - (table.TotalsRowShown ? 1 : 0));
                int totalRows = Math.Max(0, lastDataRow - firstDataRow + 1);
                int filledRows = CountFilledRows(cells, firstDataRow, range.StartColumn, lastDataRow, range.EndColumn);
                var runs = new List<ExcelContentRows.Run>();
                if (filledRows > 0) runs.Add(new ExcelContentRows.Run(firstDataRow, firstDataRow + filledRows - 1));
                // A selected range is read as given when it fits, blank rows included.
                if (filledRows > ExcelContentRows.MaxBlankRows
                    && (selectedRange == null || (long)Math.Min(filledRows, maxRows) * columnCount > remainingCells)) {
                    runs = IntersectRuns(contentRuns ??= FindContentRuns(sheet.Cells), runs[0]);
                    int blankRows = filledRows - runs.Sum(static run => run.Count);
                    if (blankRows > 0) {
                        warnings.Add(blankRows.ToString(CultureInfo.InvariantCulture) + " blank row(s) were left out of workbook table '" + table.Name
                            + "' on worksheet '" + sheet.Name + "', in stretches of more than " + ExcelContentRows.MaxBlankRows.ToString(CultureInfo.InvariantCulture) + ".");
                    }
                }

                int contentRows = runs.Sum(static run => run.Count);
                int emittedRows = Math.Min(contentRows, maxRows);
                if ((long)emittedRows * columnCount > remainingCells) {
                    warnings.Add("Workbook table '" + table.Name + "' on worksheet '" + sheet.Name + "' is not listed as a table of its own, because it needs more cell positions than excel.MaxProjectedCells ("
                        + maxCells.ToString("N0", CultureInfo.InvariantCulture) + ") leaves. Its rows are listed with the worksheet.");
                    unlistedTables.Add((sheet.Name, range));
                    continue;
                }
                if (emittedRows < contentRows) {
                    warnings.Add("Workbook table '" + table.Name + "' on worksheet '" + sheet.Name + "' was cut to the first "
                        + emittedRows.ToString(CultureInfo.InvariantCulture) + " of " + contentRows.ToString(CultureInfo.InvariantCulture) + " rows by MaxTableRows.");
                }
                remainingCells -= (long)emittedRows * columnCount;
                plans.Add(new OwnerTablePlan(sheet, table, range, cells, runs, emittedRows, totalRows,
                    // A table range is only declared, so a small file can claim a full worksheet. Keep at most 100 blank rows at its end.
                    Math.Min(totalRows - filledRows, ExcelContentRows.MaxBlankRows), firstDataRow + filledRows));
            }
        }

        var tables = new List<ReaderTable>(plans.Count);
        foreach (OwnerTablePlan plan in plans) {
            ExcelTableInfo table = plan.Table;
            int startColumn = plan.Range.StartColumn;
            int columnCount = plan.Range.EndColumn - startColumn + 1;
            string?[] sourceColumns = Enumerable.Range(0, columnCount)
                .Select(index => {
                    int tableColumnIndex = startColumn + index - table.StartColumn;
                    return tableColumnIndex >= 0
                        && tableColumnIndex < table.Columns.Count
                        && !string.IsNullOrWhiteSpace(table.Columns[tableColumnIndex].Name)
                            ? table.Columns[tableColumnIndex].Name
                            : GetExcelCellText(plan.Cells, table.StartRow, startColumn + index, string.Empty, display);
                })
                .ToArray();
            IReadOnlyList<string> columns = sourceColumns
                .Select((name, index) => string.IsNullOrEmpty(name) ? "Column " + (index + 1).ToString(CultureInfo.InvariantCulture) : name!)
                .ToArray();
            // Blank rows at the end only use what the rows of all tables leave.
            int trailingRows = Math.Min(plan.TrailingRows, maxRows - plan.EmittedRows);
            int emittedTrailingRows = (int)Math.Min(trailingRows, remainingCells / columnCount);
            remainingCells -= (long)emittedTrailingRows * columnCount;
            var rows = new List<IReadOnlyList<string>>(plan.EmittedRows + emittedTrailingRows);
            void AddRows(int firstRow, int count) {
                for (int row = firstRow; row < firstRow + count; row++) {
                    rows.Add(Enumerable.Range(0, columnCount)
                        .Select(index => GetExcelCellText(plan.Cells, row, startColumn + index, string.Empty, display))
                        .ToArray());
                }
            }
            foreach (ExcelContentRows.Run run in plan.Runs) AddRows(run.FirstRow, Math.Min(run.Count, plan.EmittedRows - rows.Count));
            AddRows(plan.FirstTrailingRow, emittedTrailingRows);

            tables.Add(new ReaderTable {
                Title = table.Name,
                Kind = "excel-table",
                Location = new ReaderLocation {
                    Path = sourcePath,
                    Sheet = plan.Sheet.Name,
                    A1Range = plan.Range.ToA1Range(),
                    SourceBlockKind = "table",
                    BlockAnchor = "excel-" + SanitizeAnchor(plan.Sheet.Name) + "-table-" + tables.Count.ToString("D4", CultureInfo.InvariantCulture),
                    TableIndex = tables.Count
                },
                Columns = columns,
                GeneratedColumns = ReaderTable.FindGeneratedColumns(columns, column => !string.IsNullOrEmpty(sourceColumns[column])),
                ColumnProfiles = ReaderTableProfiler.CreateProfiles(columns, rows),
                Rows = rows,
                TotalRowCount = plan.TotalRows,
                Truncated = plan.EmittedRows + emittedTrailingRows < plan.Runs.Sum(static run => run.Count) + plan.TrailingRows
            });
        }
        return tables;
    }

    private sealed class OwnerTablePlan {
        internal OwnerTablePlan(ExcelWorksheetInfo sheet, ExcelTableInfo table, ExcelRangeSelection range, Dictionary<(int Row, int Column), ExcelCellInfo> cells,
            IReadOnlyList<ExcelContentRows.Run> runs, int emittedRows, int totalRows, int trailingRows, int firstTrailingRow) {
            Sheet = sheet;
            Table = table;
            Range = range;
            Cells = cells;
            Runs = runs;
            EmittedRows = emittedRows;
            TotalRows = totalRows;
            TrailingRows = trailingRows;
            FirstTrailingRow = firstTrailingRow;
        }

        internal ExcelWorksheetInfo Sheet { get; }
        internal ExcelTableInfo Table { get; }
        internal ExcelRangeSelection Range { get; }
        internal Dictionary<(int Row, int Column), ExcelCellInfo> Cells { get; }
        internal IReadOnlyList<ExcelContentRows.Run> Runs { get; }
        internal int EmittedRows { get; }
        internal int TotalRows { get; }
        internal int TrailingRows { get; }
        internal int FirstTrailingRow { get; }
    }

    /// <summary>Finds the rows the worksheet itself is read with: cells with a value or a formula, without long blank stretches between them.</summary>
    private static IReadOnlyList<ExcelContentRows.Run> FindContentRuns(IReadOnlyList<ExcelCellInfo> cells) {
        var content = new ExcelContentRows();
        foreach (ExcelCellInfo cell in cells) {
            if (cell.Value is not (null or "") || !string.IsNullOrEmpty(cell.Formula)) content.Add(cell.Row, cell.Row, cell.Column, cell.Column);
        }
        return content.Runs;
    }

    private static List<ExcelContentRows.Run> IntersectRuns(IReadOnlyList<ExcelContentRows.Run> runs, ExcelContentRows.Run rows) {
        var kept = new List<ExcelContentRows.Run>();
        foreach (ExcelContentRows.Run run in runs) {
            if (run.LastRow < rows.FirstRow || run.FirstRow > rows.LastRow) continue;
            kept.Add(new ExcelContentRows.Run(Math.Max(run.FirstRow, rows.FirstRow), Math.Min(run.LastRow, rows.LastRow)));
        }
        return kept;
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
