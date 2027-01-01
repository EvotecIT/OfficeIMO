using System.Runtime.InteropServices;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Legacy;
using OfficeIMO.Reader.FormatInternals;

namespace OfficeIMO.Reader.Excel;

internal static partial class ExcelReaderAdapter {
    internal static ReaderExcelOptions Clone(ReaderExcelOptions? source) {
        ExcelReaderOptions? read = source?.ReadOptions?.Clone();
        string? sheetName = source?.SheetName;
        int? sheetNumber = source?.SheetNumber;
        if (sheetNumber == null && string.IsNullOrWhiteSpace(sheetName)) {
            sheetName = read?.SheetName;
            if (read?.SheetIndex is int index) {
                if (index < 0 || index == int.MaxValue) throw new ArgumentOutOfRangeException(nameof(read.SheetIndex));
                if (!string.IsNullOrWhiteSpace(sheetName)) throw new ArgumentException("Choose SheetName or SheetIndex, not both.", nameof(source));
                sheetNumber = index + 1;
            }
        }
        if (sheetNumber.HasValue) {
            if (sheetNumber.Value < 1) throw new ArgumentOutOfRangeException(nameof(ReaderExcelOptions.SheetNumber), "Worksheet positions start at one.");
            if (!string.IsNullOrWhiteSpace(sheetName)) throw new ArgumentException("Choose SheetName or SheetNumber, not both.", nameof(source));
        }
        if (source?.MaxProjectedCells < 1)
            throw new ArgumentOutOfRangeException(nameof(ReaderExcelOptions.MaxProjectedCells), "The cell limit must be positive.");
        return new ReaderExcelOptions {
            SheetName = sheetName,
            SheetNumber = sheetNumber,
            A1Range = source?.A1Range ?? read?.A1Range,
            HasHeaderRow = source?.HasHeaderRow ?? true,
            ChunkRows = Math.Max(1, source?.ChunkRows ?? 200),
            MaxProjectedCells = source?.MaxProjectedCells ?? new ReaderExcelOptions().MaxProjectedCells,
            ReadOptions = read,
            CellText = source?.CellText ?? ReaderExcelCellText.Formatted,
            CellTextCulture = source?.CellTextCulture ?? System.Globalization.CultureInfo.InvariantCulture,
            LegacyImport = LegacySpreadsheetReaderAdapter.Clone(source?.LegacyImport)
        };
    }

    /// <summary>Resolves a positional selection once in the native owner, on a per-read option snapshot.</summary>
    private static ReaderExcelOptions ResolveSheet(ReaderExcelOptions options, ExcelDocumentReader reader) {
        if (!options.SheetNumber.HasValue) return options;
        var names = reader.GetSheetNames();
        int number = options.SheetNumber.Value;
        if (number > names.Count) throw new ArgumentOutOfRangeException(nameof(options.SheetNumber), number, "The workbook has no worksheet at this position.");
        var resolved = Clone(options);
        resolved.SheetName = names[number - 1];
        resolved.SheetNumber = null;
        return resolved;
    }

    internal static OfficeDocumentReadResult ReadDocument(
        string path,
        ReaderOptions readerOptions,
        ReaderExcelOptions options,
        CancellationToken cancellationToken) {
        using ExcelDocument document = LoadForProjection(path, readerOptions, cancellationToken, out var sourceWarnings);
        using ExcelDocumentReader reader = CreateProjectionReader(document, options, cancellationToken, out ExcelCellDisplayText? display);
        options = ResolveSheet(options, reader);
        IReadOnlyList<string>? warnings = Combine(sourceWarnings, BuildSourceWarnings(document));
        var unreadSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        ReaderChunk[] chunks = Extract(document, reader, path, readerOptions, options, warnings, cancellationToken, unreadSheets).ToArray();
        ReaderImageAssets? images = readerOptions.Projection == ReaderProjection.TextAndMetadata ? null : ExcelImageAssets.Collect(
            document, path, readerOptions, options.SheetName, options.A1Range, chunks, cancellationToken);
        OfficeDocumentReadResult result = DocumentReaderEngine.CreateDocumentResult(
            chunks,
            ReaderInputKind.Excel,
            capabilities: new[] { OfficeDocumentReaderBuilderExcelExtensions.HandlerId },
            assets: images?.Results);
        AttachWarningsWhenEmpty(result, chunks, warnings, path);
        ExcelWorkbookInfo snapshot = document.Inspect(null, cancellationToken, includeCellPresentation: false, options.SheetName, annotatedCellsOnly: true);
        result = ExcelRichMapping.Apply(snapshot, readerOptions, options, result, display, unreadSheets);
        result = ExcelInspectionProjection.Apply(document, snapshot, readerOptions, options, result, cancellationToken);
        return images?.Report(result) ?? result;
    }

    internal static OfficeDocumentReadResult ReadDocument(
        Stream stream,
        string? sourceName,
        ReaderOptions readerOptions,
        ReaderExcelOptions options,
        CancellationToken cancellationToken) {
        using ExcelDocument document = LoadForProjection(stream, sourceName, readerOptions, cancellationToken, out var sourceWarnings);
        using ExcelDocumentReader reader = CreateProjectionReader(document, options, cancellationToken, out ExcelCellDisplayText? display);
        options = ResolveSheet(options, reader);
        string logicalName = string.IsNullOrWhiteSpace(sourceName) ? "workbook.xlsx" : sourceName!;
        IReadOnlyList<string>? warnings = Combine(sourceWarnings, BuildSourceWarnings(document));
        var unreadSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        ReaderChunk[] chunks = Extract(document, reader, logicalName, readerOptions, options, warnings, cancellationToken, unreadSheets).ToArray();
        ReaderImageAssets? images = readerOptions.Projection == ReaderProjection.TextAndMetadata ? null : ExcelImageAssets.Collect(
            document, logicalName, readerOptions, options.SheetName, options.A1Range, chunks, cancellationToken);
        OfficeDocumentReadResult result = DocumentReaderEngine.CreateDocumentResult(
            chunks,
            ReaderInputKind.Excel,
            capabilities: new[] { OfficeDocumentReaderBuilderExcelExtensions.HandlerId },
            assets: images?.Results);
        AttachWarningsWhenEmpty(result, chunks, warnings, logicalName);
        ExcelWorkbookInfo snapshot = document.Inspect(null, cancellationToken, includeCellPresentation: false, options.SheetName, annotatedCellsOnly: true);
        result = ExcelRichMapping.Apply(snapshot, readerOptions, options, result, display, unreadSheets);
        result = ExcelInspectionProjection.Apply(document, snapshot, readerOptions, options, result, cancellationToken);
        return images?.Report(result) ?? result;
    }

    internal static OfficeDocumentReadResult Project(
        ExcelDocument document,
        string sourceName,
        ReaderOptions readerOptions,
        ReaderExcelOptions options,
        CancellationToken cancellationToken,
        IReadOnlyList<string>? sourceWarnings = null,
        string capabilityId = OfficeDocumentReaderBuilderExcelExtensions.LegacyHandlerId) {
        using ExcelDocumentReader reader = CreateProjectionReader(document, options, cancellationToken, out ExcelCellDisplayText? display);
        options = ResolveSheet(options, reader);
        IReadOnlyList<string>? warnings = Combine(sourceWarnings, BuildSourceWarnings(document));
        var unreadSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        ReaderChunk[] chunks = Extract(document, reader, sourceName, readerOptions, options,
            warnings, cancellationToken, unreadSheets).ToArray();
        ReaderImageAssets? images = readerOptions.Projection == ReaderProjection.TextAndMetadata ? null : ExcelImageAssets.Collect(
            document, sourceName, readerOptions, options.SheetName, options.A1Range, chunks, cancellationToken);
        OfficeDocumentReadResult result = DocumentReaderEngine.CreateDocumentResult(
            chunks,
            ReaderInputKind.Excel,
            capabilities: new[] { capabilityId },
            assets: images?.Results);
        AttachWarningsWhenEmpty(result, chunks, warnings, sourceName);
        ExcelWorkbookInfo snapshot = document.Inspect(null, cancellationToken, includeCellPresentation: false, options.SheetName, annotatedCellsOnly: true);
        result = ExcelRichMapping.Apply(snapshot, readerOptions, options, result, display, unreadSheets);
        result = ExcelInspectionProjection.Apply(document, snapshot, readerOptions, options, result, cancellationToken);
        return images?.Report(result) ?? result;
    }

    /// <summary>Opens the tabular reader with displayed-text conversion when formatted cell text is selected.</summary>
    internal static ExcelDocumentReader CreateProjectionReader(ExcelDocument document, ReaderExcelOptions options,
        CancellationToken cancellationToken) =>
        CreateProjectionReader(document, options, cancellationToken, out _);

    internal static ExcelDocumentReader CreateProjectionReader(ExcelDocument document, ReaderExcelOptions options,
        CancellationToken cancellationToken, out ExcelCellDisplayText? display) {
        ExcelReaderOptions readOptions = (options.ReadOptions ?? new ExcelReaderOptions()).WithCancellationToken(cancellationToken);
        if (options.CellText == ReaderExcelCellText.Formatted) {
            readOptions = ExcelCellDisplayText.Apply(document, readOptions, options.CellTextCulture);
        }
        display = readOptions.DisplayText;
        return NativeReaderAdmission.Load(() => document.CreateReader(readOptions));
    }

    private static void AttachWarningsWhenEmpty(OfficeDocumentReadResult result, IReadOnlyList<ReaderChunk> chunks,
        IReadOnlyList<string>? warnings, string sourceName) {
        if (chunks.Count != 0 || warnings is not { Count: > 0 }) return;
        var warningLocation = new ReaderLocation { Path = sourceName };
        result.Diagnostics = result.Diagnostics
            .Concat(warnings.Distinct(StringComparer.Ordinal).Select(warning => DocumentReaderEngine.BuildWarningDiagnostic(warning, warningLocation)))
            .ToArray();
    }

    internal static bool ProbeEncryptedOpenXml(
        Stream stream, string? sourceName, ReaderOptions options, CancellationToken cancellationToken) {
        if (string.IsNullOrEmpty(options.OpenPassword) || !stream.CanSeek) return false;
        long position = stream.Position;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            using ExcelDocument document = Load(stream, sourceName, options, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return string.Equals(ExcelPartRef.Workbook(document).Name, "/xl/workbook.xml",
                StringComparison.OrdinalIgnoreCase);
        } catch (OperationCanceledException) {
            throw;
        } catch (OfficeLimitExceededException exception) when (ReaderLimit.IsTerminal(exception, includeAdmission: false) || OpenXmlReaderAdmission.IsPackageLimit(exception)) {
            throw;
        } catch (OfficePackageSecurityException) {
            throw;
        } catch {
            return false;
        } finally {
            stream.Position = position;
        }
    }

    internal static ExcelDocument Load(string path, ReaderOptions options, CancellationToken cancellationToken = default) {
        var loadOptions = new ExcelLoadOptions {
            ImportsLegacySpreadsheetFormats = false,
            AccessMode = OfficeDocumentAccessMode.ReadOnly,
            AllowBinaryProjection = options.Projection == ReaderProjection.Full,
            CaptureSourcePackageSecurity = options.Inspection?.IncludePackageContent == true,
            PackageSecurity = OpenXmlReaderAdmission.Policy(options, ExcelLoadOptions.DefaultMaxInputBytes),
            PackageOptions = options.OpenXmlMaxCharactersInPart.HasValue
                ? new OfficeOpenXmlPackageOptions { MaxCharactersInPart = options.OpenXmlMaxCharactersInPart.Value }
                : null
        };
        try {
            return OpenXmlReaderAdmission.Load(options, () => ExcelDocument.Load(path, loadOptions, cancellationToken));
        } catch (Exception exception) when (OpenXmlReaderAdmission.CanRetryEncrypted(exception, options)) {
            loadOptions.Password = options.OpenPassword;
            return OpenXmlReaderAdmission.Load(options, () => ExcelDocument.Load(path, loadOptions, cancellationToken));
        }
    }

    internal static ExcelDocument Load(Stream stream, string? sourceName, ReaderOptions options, CancellationToken cancellationToken = default) {
        var loadOptions = new ExcelLoadOptions {
            ImportsLegacySpreadsheetFormats = false,
            AccessMode = OfficeDocumentAccessMode.ReadOnly,
            AllowBinaryProjection = options.Projection == ReaderProjection.Full,
            CaptureSourcePackageSecurity = options.Inspection?.IncludePackageContent == true,
            PackageSecurity = OpenXmlReaderAdmission.Policy(options, ExcelLoadOptions.DefaultMaxInputBytes),
            PackageOptions = options.OpenXmlMaxCharactersInPart.HasValue
                ? new OfficeOpenXmlPackageOptions { MaxCharactersInPart = options.OpenXmlMaxCharactersInPart.Value }
                : null
        };
        if (stream.CanSeek) stream.Position = 0;
        try {
            return OpenXmlReaderAdmission.Load(options, () => LoadSnapshotOrStream(stream, loadOptions, cancellationToken));
        } catch (Exception exception) when (stream.CanSeek && OpenXmlReaderAdmission.CanRetryEncrypted(exception, options)) {
            stream.Position = 0;
            loadOptions.Password = options.OpenPassword;
            return OpenXmlReaderAdmission.Load(options, () => ExcelDocument.Load(stream, loadOptions, cancellationToken));
        }
    }

    /// <summary>The merged ranges that begin in the rows of a table, or in its header, which every table of the sheet repeats.</summary>
    private static IReadOnlyList<ReaderTableMergedCell> MapMergedCells(ExcelMergedRangeInfo[] merges, ExcelExtractTable table) {
        if (merges.Length == 0) return Array.Empty<ReaderTableMergedCell>();
        int headerRows = table.HeaderRow > 0 ? 1 : 0;
        var spans = new List<(int Row, int Column, int RowSpan, int ColumnSpan)>();
        if (headerRows > 0) AddSpans(table.HeaderRow, table.HeaderRow + 1, 0, joined: table.FirstRow == table.HeaderRow + 1);
        AddSpans(table.FirstRow, table.FirstRow + table.Rows.Count, headerRows, joined: true);
        return ReaderTableMergedCells.Create(spans, headerRows, table.Columns, table.Rows, column => !table.HasHeaderValue[column]);

        void AddSpans(int firstRow, int endRow, int tableRow, bool joined) {
            int low = 0, high = merges.Length;
            while (low < high) {
                int middle = low + (high - low) / 2;
                if (merges[middle].StartRow < firstRow) low = middle + 1;
                else high = middle;
            }
            for (; low < merges.Length && merges[low].StartRow < endRow; low++) {
                ExcelMergedRangeInfo merge = merges[low];
                int column = merge.StartColumn - table.FirstColumn, columnSpan = merge.EndColumn - merge.StartColumn + 1;
                if (table.ColumnNumbers is { } numbers) {
                    // Blank columns that were left out take the merged columns among them along.
                    column = numbers.Count(number => number < merge.StartColumn);
                    columnSpan = numbers.Count(number => number >= merge.StartColumn && number <= merge.EndColumn);
                    if (columnSpan == 0) continue;
                }
                spans.Add((merge.StartRow - firstRow + tableRow, column, joined ? merge.EndRow - merge.StartRow + 1 : 1, columnSpan));
            }
        }
    }

    private static ExcelDocument LoadSnapshotOrStream(Stream stream, ExcelLoadOptions options, CancellationToken cancellationToken) {
        if (ReaderInputLimits.TryGetOwnedSnapshotMemory(stream, out ReadOnlyMemory<byte> snapshot)
            && MemoryMarshal.TryGetArray(snapshot, out ArraySegment<byte> segment)
            && segment.Array is byte[] bytes && segment.Offset == 0 && segment.Count == bytes.Length
            && ExcelDocument.TryLoadOwnedReadOnlyZipSnapshot(bytes, options, cancellationToken) is ExcelDocument document) {
            return document;
        }

        return ExcelDocument.Load(stream, options, cancellationToken);
    }

    private static IEnumerable<ReaderChunk> ExtractNative(
        ExcelDocument document,
        ExcelDocumentReader reader,
        string sourceName,
        ReaderOptions readerOptions,
        ReaderExcelOptions options,
        IReadOnlyList<string>? legacyWarnings,
        ISet<string>? unreadSheets,
        CancellationToken cancellationToken) {
        IReadOnlyList<string> sheets = string.IsNullOrWhiteSpace(options.SheetName)
            ? reader.GetSheetNames()
            : new[] { options.SheetName!.Trim() };
        // A chart sheet is read at its place among the tabs. A cell range selects cells, which it does not have.
        IReadOnlyList<ExcelChartSheet> chartSheets = document.ChartSheets;
        bool cellsOnly = !string.IsNullOrWhiteSpace(options.A1Range);
        if (chartSheets.Count > 0 && string.IsNullOrWhiteSpace(options.SheetName)) {
            var readable = new HashSet<string>(sheets.Concat(chartSheets.Select(static sheet => sheet.Name)), StringComparer.OrdinalIgnoreCase);
            sheets = document.GetTabNames().Where(readable.Contains).ToArray();
        }
        int tableIndex = 0;
        bool firstChunk = true;
        var chunking = new ExcelExtractChunkingOptions {
            MaxChars = readerOptions.MaxChars,
            MaxTableRows = readerOptions.MaxTableRows,
            MaxProjectedCells = options.MaxProjectedCells
        };
        OfficeLimitExceededException? unread = null;
        bool anyRead = false;
        for (int sheetIndex = 0; sheetIndex < sheets.Count; sheetIndex++) {
            string sheet = sheets[sheetIndex];
            int nextSheet = sheetIndex + 1;
            chunking.ShareCells = available => ShareCells(available, sheets.Skip(nextSheet).Where(name =>
                !chartSheets.Any(chart => string.Equals(chart.Name, name, StringComparison.OrdinalIgnoreCase))), reader, options, cancellationToken);
            if (chartSheets.FirstOrDefault(candidate => string.Equals(candidate.Name, sheet, StringComparison.OrdinalIgnoreCase)) is { } chartSheet) {
                if (cellsOnly) continue;
                foreach (ReaderChunk chunk in ExtractChartSheet(chartSheet, sourceName, readerOptions, firstChunk ? legacyWarnings : null, cancellationToken)) {
                    yield return chunk;
                    firstChunk = false;
                    // A chunk that only reports a damaged chart sheet has no text.
                    anyRead |= chunk.Text.Length > 0;
                }
                continue;
            }
            ExcelSheet? worksheet = document.Sheets.FirstOrDefault(candidate => string.Equals(candidate.Name, sheet, StringComparison.OrdinalIgnoreCase));
            IReadOnlyList<string>? sheetWarnings = worksheet == null ? null : BuildSheetWarnings(worksheet);
            ExcelMergedRangeInfo[] merges = worksheet == null || readerOptions.Projection == ReaderProjection.Text ? Array.Empty<ExcelMergedRangeInfo>()
                : worksheet.GetViewMergedRanges().OrderBy(static merge => merge.StartRow).ToArray();
            using IEnumerator<ExcelExtractChunk> rows = reader.ExtractChunks(
                         sheet,
                         options.A1Range,
                         new ExcelExtractionExtensions.ExcelExtractOptions {
                             HasHeaderRow = options.HasHeaderRow,
                             ChunkRows = options.ChunkRows,
                             EmitMarkdownTable = readerOptions.Projection == ReaderProjection.Full,
                             DisplayProvider = options.CellText == ReaderExcelCellText.Formatted ? options.CellTextCulture : null
                         },
                         chunking,
                         sourceName,
                         cancellationToken).GetEnumerator();
            // The limit is checked before the first row, which also decides how many rows of the worksheet fit.
            bool hasRows = false;
            try {
                hasRows = rows.MoveNext();
                anyRead = true;
                // The workbook tables of a cut worksheet would bring back the rows that did not fit.
                if (chunking.RowsCut) unreadSheets?.Add(sheet);
            } catch (OfficeLimitExceededException exception) when (exception.LimitName == nameof(ExcelExtractChunkingOptions.MaxProjectedCells)) {
                unread ??= exception;
                unreadSheets?.Add(sheet);
                sheetWarnings = Combine(sheetWarnings, new[] {
                    "The cells of worksheet '" + sheet + "' were not read. They need more cell positions than excel.MaxProjectedCells (" +
                    options.MaxProjectedCells.ToString("N0", System.Globalization.CultureInfo.InvariantCulture) +
                    ") leaves for this workbook. Raise it in the reader options, or select a smaller range." });
            }
            for (; hasRows; hasRows = rows.MoveNext()) {
                ExcelExtractChunk source = rows.Current;
                ReaderTable[] tables = source.Tables.Select(table => new ReaderTable {
                    Title = table.Title,
                    Columns = table.Columns,
                    GeneratedColumns = ReaderTable.FindGeneratedColumns(table.Columns, column => table.HasHeaderValue[column]),
                    Rows = table.Rows,
                    MergedCells = MapMergedCells(merges, table),
                    TotalRowCount = table.TotalRowCount,
                    Truncated = table.Truncated,
                    ColumnProfiles = ReaderTableProfiler.CreateProfiles(table.Columns, table.Rows),
                    Location = new ReaderLocation {
                        Path = source.Location.Path,
                        Sheet = source.Location.Sheet,
                        A1Range = source.Location.A1Range,
                        SourceBlockIndex = source.Location.BlockIndex,
                        SourceBlockKind = "table",
                        TableIndex = tableIndex++
                    }
                }).ToArray();
                yield return new ReaderChunk {
                    Id = source.Id,
                    Kind = ReaderInputKind.Excel,
                    Location = new ReaderLocation {
                        Path = source.Location.Path,
                        Sheet = source.Location.Sheet,
                        A1Range = source.Location.A1Range,
                        BlockIndex = source.Location.BlockIndex,
                        SourceBlockIndex = source.Location.BlockIndex,
                        SourceBlockKind = "sheet"
                    },
                    Text = source.Text,
                    Markdown = source.Markdown,
                    Tables = tables,
                    Warnings = Combine(firstChunk ? Combine(source.Warnings, legacyWarnings) : source.Warnings, sheetWarnings)
                };
                sheetWarnings = null;
                firstChunk = false;
            }
            if (worksheet == null) continue;
            foreach (ReaderChunk chunk in ExtractTextOutsideCells(worksheet, sourceName, readerOptions, options.A1Range,
                sheetWarnings, firstChunk ? legacyWarnings : null, cancellationToken)) {
                yield return chunk;
                firstChunk = false;
            }
        }
        if (unread != null && !anyRead) throw unread;
    }

    /// <summary>What a worksheet may take of the cells that are left, when it needs more. Smaller worksheets after it are still read
    /// whole, and larger ones share the rest evenly.</summary>
    private static long ShareCells(long available, IEnumerable<string> laterSheets, ExcelDocumentReader reader, ReaderExcelOptions options,
        CancellationToken cancellationToken) {
        if (available <= 0) return 0;
        var needs = laterSheets.Select(name => reader.CountCells(name, options.A1Range, options.HasHeaderRow, available, cancellationToken)).ToList();
        needs.Sort();
        for (int index = 0; index < needs.Count; index++) {
            long share = available / (needs.Count - index + 1);
            if (needs[index] > share) return share;
            available -= needs[index];
        }
        return available;
    }

    internal static IReadOnlyList<string>? BuildSourceWarnings(ExcelDocument document) {
        if (document.EarlyBiffImportReport is LegacyImportReport early) {
            var earlyWarnings = new List<string> { "Early BIFF import profile: " + early.SourceFormatId + "." };
            AddBounded(earlyWarnings, early.Diagnostics.Select(static item => item.Code + " - " + item.Message),
                8, "Additional early BIFF import diagnostics were omitted.");
            return earlyWarnings;
        }
        if (document.SourceFormat != ExcelFileFormat.Xls) {
            IReadOnlyList<string> damaged = document.GetDamagedPropertyParts();
            return damaged.Count == 0 ? null : new[] { "The " + string.Join(" and ", damaged) + " properties of the workbook are missing or damaged." };
        }

        var warnings = new List<string>();
        AddBounded(warnings, document.LegacyXlsImportDiagnostics.Select(static item => "Legacy XLS import diagnostic: " + item), 8, "Additional legacy XLS import diagnostics were omitted.");
        AddBounded(warnings, document.LegacyXlsUnsupportedFeatures.Select(static item => $"Legacy XLS unsupported feature: {item.Code} ({item.Kind}) - {item.Description}"), 8, "Additional legacy XLS unsupported features were omitted.");
        AddBounded(warnings, document.LegacyXlsPreservedFeatures.Select(static item => $"Legacy XLS preserved feature: {item.Code} ({item.Kind}) - {item.Description}"), 8, "Additional legacy XLS preserved features were omitted.");
        AddBounded(warnings, document.LegacyXlsUnsupportedSheets.Select(static item => $"Legacy XLS unsupported sheet: {item.Name} ({item.Kind}, {item.VisibilityName})"), 8, "Additional legacy XLS unsupported sheets were omitted.");
        AddBounded(warnings, document.LegacyXlsCompoundFeatures.Select(static item => $"Legacy XLS compound feature: {item.Kind} - entries: {item.Entries.Count}"), 8, "Additional legacy XLS compound features were omitted.");
        return warnings.Count == 0 ? null : warnings;
    }

    private static IReadOnlyList<string>? Combine(IReadOnlyList<string>? first, IReadOnlyList<string>? second) {
        if (second == null || second.Count == 0) return first;
        if (first == null || first.Count == 0) return second;
        return first.Concat(second).ToArray();
    }

    private static void AddBounded(List<string> target, IEnumerable<string> values, int maxItems, string overflowMessage) {
        int count = 0;
        foreach (string value in values) {
            if (count < maxItems && !string.IsNullOrWhiteSpace(value)) target.Add(value);
            count++;
        }
        if (count > maxItems) target.Add(overflowMessage);
    }
}
