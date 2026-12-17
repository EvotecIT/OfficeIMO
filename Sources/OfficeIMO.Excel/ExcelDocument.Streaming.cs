#pragma warning disable RS0026 // A required format in the first position keeps every existing call unambiguous.
using System.IO.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    /// <summary>Creates a bounded-memory XLSX writer. Dispose publishes the completed file atomically.</summary>
    public static ExcelWorkbookWriter CreateWriter(string path, ExcelWriterOptions? options = null, OfficeTheme? theme = null) =>
        CreateWriter(ExcelFileFormat.Xlsx, path, options, theme);

    /// <summary>Creates a row writer for the selected Excel format. Dispose publishes the file atomically.</summary>
    /// <remarks>XLSX and XLSB stream rows. XLS stages native BIFF records; text uses inline labels unless SharedStrings is set or it exceeds 255 characters.</remarks>
    public static ExcelWorkbookWriter CreateWriter(ExcelFileFormat format, string path, ExcelWriterOptions? options = null, OfficeTheme? theme = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        var snapshot = CreateStreamingOptions(options, format);
        var conflict = OfficeFileCommit.ForSave(snapshot.FileConflict, nameof(ExcelWriterOptions.FileConflict));
        if (conflict == OfficeFileCommit.ConflictPolicy.FailIfExists && File.Exists(fullPath)) throw new IOException("The destination file already exists.");
        var output = OfficeFileCommit.CreateTemporaryFile(fullPath, FileOptions.SequentialScan, out string temporaryPath);
        try { return new ExcelWorkbookWriter(new StreamingWorkbook(output, snapshot, theme ?? OfficeTheme.Modern, false, fullPath, temporaryPath, format, conflict)); }
        catch { output.Dispose(); File.Delete(temporaryPath); throw; }
    }

    /// <summary>Creates a bounded-memory XLSX writer over a writable stream, including non-seekable streams.</summary>
    /// <remarks>A failed operation may leave a partial workbook in a caller stream. Use a path for atomic publication.</remarks>
    public static ExcelWorkbookWriter CreateWriter(Stream stream, ExcelWriterOptions? options = null, OfficeTheme? theme = null, bool leaveOpen = false) =>
        CreateWriter(ExcelFileFormat.Xlsx, stream, options, theme, leaveOpen);

    /// <summary>Creates a row writer for the selected format over a writable, optionally non-seekable stream.</summary>
    /// <remarks>Binary formats default to plain worksheets and reject tables, automatic sizing and declared styles.
    /// A failed operation may leave a partial workbook in a caller stream. Use a path for atomic publication.</remarks>
    public static ExcelWorkbookWriter CreateWriter(ExcelFileFormat format, Stream stream, ExcelWriterOptions? options = null, OfficeTheme? theme = null, bool leaveOpen = false) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The destination stream must be writable.", nameof(stream));
        var snapshot = CreateStreamingOptions(options, format);
        return new ExcelWorkbookWriter(new StreamingWorkbook(stream, snapshot, theme ?? OfficeTheme.Modern, leaveOpen, format: format));
    }

    private static ExcelWriterOptions CreateStreamingOptions(ExcelWriterOptions? options, ExcelFileFormat format) {
        if (format is not ExcelFileFormat.Xlsx and not ExcelFileFormat.Xlsb and not ExcelFileFormat.Xls)
            throw new ArgumentOutOfRangeException(nameof(format));
        var snapshot = CreateRowWriteOptions(options ?? new ExcelWriterOptions { CreateTable = format == ExcelFileFormat.Xlsx });
        // The writer and its nested save settings each set an output limit; the smaller one bounds the output.
        snapshot.MaxOutputBytes = Math.Min(snapshot.MaxOutputBytes, snapshot.SaveOptions.MaxOutputBytes);
        // Likewise either one can ask to keep an existing file.
        if (snapshot.FileConflict == OfficeFileConflictPolicy.Replace) snapshot.FileConflict = snapshot.SaveOptions.FileConflict;
        if (snapshot.SharedStrings && format != ExcelFileFormat.Xls)
            throw new ArgumentException("The streaming writer requires SharedStrings=false.", nameof(options));
        if (snapshot.SaveOptions.XlsbUseSharedStrings is bool shared && (shared || format != ExcelFileFormat.Xlsb))
            throw new NotSupportedException("Row writers store XLSB text inline, and XlsbUseSharedStrings applies to XLSB output only.");
        snapshot.Title = string.IsNullOrWhiteSpace(snapshot.Title) ? null : snapshot.Title;
        var (firstRow, firstColumn) = ExcelA1.ParseCellRef(snapshot.Address);
        if (!snapshot.IncludeCellReferences && firstColumn != 1)
            throw new ArgumentException("Column offsets require explicit cell references.", nameof(options));
        if (snapshot.ColumnFormat != null) {
            var formats = new ExcelColumnFormatPlan();
            foreach (ExcelColumnFormatRule rule in snapshot.ColumnFormat.Rules)
                formats.AddFormat(rule.Header, rule.ResolveNumberFormat(), rule.IncludeHeaderRow, rule.AutoFit);
            snapshot.ColumnFormat = formats;
        }
        snapshot.DocumentProperties = snapshot.DocumentProperties?.ToDictionary(item => item.Key, item => item.Value, StringComparer.OrdinalIgnoreCase);
        ValidateStreamingDocumentProperties(snapshot.DocumentProperties);
        if (format != ExcelFileFormat.Xlsx && (snapshot.CreateTable || snapshot.AutoFit || snapshot.BoldHeaders ||
            snapshot.FreezeHeader || snapshot.FreezeFirstColumn ||
            snapshot.Title != null || firstRow != 1 || firstColumn != 1 || snapshot.ColumnFormat != null ||
            snapshot.DocumentProperties?.Count > 0 || RequiresStreamingSavePass(snapshot.SaveOptions) || snapshot.Styles?.Count > 0 ||
            snapshot.DefaultRowStyle != null || snapshot.ColumnStyles?.Count > 0))
            throw new NotSupportedException("Binary row writers support plain worksheets at A1 without tables, sizing, titles, freeze panes, declared or column styles, document properties or final save policies.");
        if (format == ExcelFileFormat.Xls && snapshot.RequireStreaming)
            throw new NotSupportedException("XLS requires native record buffering. Use XLSX or XLSB for bounded row streaming.");
        snapshot.RequireStreaming = format != ExcelFileFormat.Xls;
        snapshot.Styles = snapshot.Styles?.ToDictionary(item => item.Key, item => item.Value.Snapshot(), StringComparer.Ordinal);
        snapshot.ColumnStyles = snapshot.ColumnStyles?.ToDictionary(item => item.Key, item => item.Value);
        return snapshot;
    }

    /// <summary>Stages a password-protected package in memory and fails as soon as it outgrows MaxInMemoryPackageBytes.</summary>
    private sealed class StreamingPackageBuffer : OfficeBoundedMemoryStream {
        internal StreamingPackageBuffer(long maximumBytes) : base(Math.Min(maximumBytes, int.MaxValue)) { }

        protected override Exception CreateLimitException(long maximumBytes) =>
            CreatePackageMaterializationLimitException(StreamingMemoryLimitMessage);
    }

    /// <summary>Owns the existing native row writer's incremental package and deferred workbook metadata.</summary>
    internal sealed class StreamingWorkbook : IDisposable {
        private readonly Stream _output;
        private readonly Stream? _stagedDestination;
        private readonly string? _stagedPath;
        // A password-protected workbook is staged in memory, so its unencrypted package never reaches the disk.
        private readonly MemoryStream? _plainPackage;
        private readonly Stream? _encryptedDestination;
        private readonly OfficePositionReportingWriteStream? _position;
        private ExcelPackageArchive? _archive;
        private readonly ExcelFileFormat _format;
        private BinaryStreamingWorkbook? _binary;
        private readonly ExcelWriterOptions _options;
        private readonly (string? Core, string? Application) _documentProperties;
        private readonly OfficeTheme _theme;
        private readonly bool _leaveOpen;
        private readonly string? _path;
        private readonly string? _temporaryPath;
        private readonly OfficeFileCommit.ConflictPolicy _conflict;
        private readonly List<DirectDataSetSheetModel> _sheets = new();
        private readonly HashSet<string> _names = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _tableNames = new(StringComparer.OrdinalIgnoreCase);
        private bool _failed;
        private bool _disposed;
        private int _busy;
        private readonly OfficeSaveReport _saving = new("Excel");
        private ExcelTabularStylePlan? _styles;

        internal long? MaximumTemporaryBytes {
            get {
                if (_disposed) throw new ObjectDisposedException(nameof(ExcelWorkbookWriter));
                if (_failed) throw new InvalidOperationException("A failed streaming workbook cannot accept more tables.");
                if (Volatile.Read(ref _busy) != 0) throw new InvalidOperationException("Complete the current table before beginning another table.");
                return _options.SaveOptions.MaxTemporaryPackageBytes;
            }
        }

        internal StreamingWorkbook(Stream output, ExcelWriterOptions options, OfficeTheme theme, bool leaveOpen,
            string? path = null, string? temporaryPath = null, ExcelFileFormat format = ExcelFileFormat.Xlsx,
            OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ConflictPolicy.Replace) {
            _options = options; _theme = theme; _leaveOpen = leaveOpen;
            _path = path; _temporaryPath = temporaryPath; _format = format; _conflict = conflict;
            // MaxOutputBytes bounds what reaches the caller's stream; path saves check the completed file before it is published.
            if (path == null) output = new OfficeLimitedWriteStream(output, options.MaxOutputBytes, leaveOpen, seekable: true);
            _documentProperties = WriteStreamingDocumentProperties(options.DocumentProperties);
            if (format == ExcelFileFormat.Xlsx && options.SaveOptions.ResolvePassword(null) != null) {
                _encryptedDestination = output;
                // Bounding the staging buffer makes an oversized export fail while rows are written, not at finalization.
                _output = _plainPackage = options.SaveOptions.MaxInMemoryPackageBytes is long memoryLimit
                    ? new StreamingPackageBuffer(memoryLimit) : new MemoryStream();
            } else if (path == null && ChecksStreamingTemporaryBudget(options.SaveOptions)) {
                _stagedDestination = output;
                _stagedPath = Path.Combine(Path.GetTempPath(), "OfficeIMO-Excel-Package-" + Guid.NewGuid().ToString("N") + ".xlsx");
                _output = OfficeTemporaryFile.CreateAtPath(_stagedPath, 4096, FileOptions.None);
            } else _output = output;
            _position = _output.CanSeek ? null : new OfficePositionReportingWriteStream(_output);
        }

        internal async Task<ExcelDataSetImportResult> WriteTable<T>(string name, IAsyncEnumerable<T> rows, IReadOnlyList<string> headers,
            Action<ExcelTabularRowWriter, T> writeRow, CancellationToken cancellationToken, bool? includeHeaderRow = null) {
            if (_disposed) throw new ObjectDisposedException(nameof(ExcelWorkbookWriter));
            if (Interlocked.CompareExchange(ref _busy, 1, 0) != 0)
                throw new InvalidOperationException("Complete the current table before writing another table.");
            try {
                if (_failed) throw new InvalidOperationException("A failed streaming workbook cannot accept more tables.");
                ArgumentNullException.ThrowIfNull(rows);
                ArgumentNullException.ThrowIfNull(headers);
                ArgumentNullException.ThrowIfNull(writeRow);
                if (headers.Count == 0 || headers.Count > (_format == ExcelFileFormat.Xls ? 256 : ExcelA1.MaxColumns))
                    throw new ArgumentException(_format == ExcelFileFormat.Xls ? "Supply between one and 256 column headers." : "Supply between one and 16384 column headers.", nameof(headers));
                ValidateTabularHeaders(headers);
                ArgumentException.ThrowIfNullOrWhiteSpace(name);
                cancellationToken.ThrowIfCancellationRequested();
                string sheetName = DirectDataSetWorkbookModel.SanitizeSheetName(name);
                if (!_names.Add(sheetName)) throw new ArgumentException("Worksheet names must be unique after sanitizing.", nameof(name));
                var names = headers.ToArray();
                var types = Enumerable.Repeat(typeof(object), names.Length).ToArray();
                var table = DirectDataSetTableModel.FromRows(names, types, Array.Empty<object?[]>());
                ExcelWriterOptions sheetOptions = _options;
                if (includeHeaderRow.HasValue && includeHeaderRow.Value != _options.IncludeHeaderRow) {
                    if (_format != ExcelFileFormat.Xlsx) throw new InvalidOperationException("Per-sheet headers require an XLSX streaming writer.");
                    sheetOptions = _options.Clone();
                    sheetOptions.IncludeHeaderRow = includeHeaderRow.Value;
                }
                var styleOptions = PrepareStreamingStyles(sheetOptions, names);
                var styles = ExcelTabularStylePlan.Create(styleOptions, names.Length, cancellationToken, _theme);
                _styles ??= styles;
                var layout = new StreamingWorksheetLayout(sheetOptions, names, styles);
                string? tableName = sheetOptions.CreateTable
                    ? DirectDataSetWorkbookModel.SanitizeTableName(string.IsNullOrWhiteSpace(sheetOptions.TableName) ? name : sheetOptions.TableName!) : null;
                if (tableName != null) {
                    if (string.IsNullOrWhiteSpace(sheetOptions.TableName))
                        tableName = DirectDataSetWorkbookModel.GetUniqueName(tableName, _tableNames, 255);
                    else if (!_tableNames.Add(tableName))
                        throw new ArgumentException("Table names must be unique after sanitizing.", nameof(name));
                }
                var sheet = new DirectDataSetSheetModel(_sheets.Count + 1, sheetName, tableName, "", table,
                    sheetOptions.TableStyle, sheetOptions.IncludeHeaderRow, sheetOptions.IncludeAutoFilter, sheetOptions.CreateTable,
                    false, false, null, sheetOptions.CellValueNumberFormats,
                    showFirstColumn: sheetOptions.ShowFirstColumn, showLastColumn: sheetOptions.ShowLastColumn,
                    showRowStripes: sheetOptions.ShowRowStripes, showColumnStripes: sheetOptions.ShowColumnStripes,
                    includeCellReferences: sheetOptions.IncludeCellReferences) { StreamingLayout = layout };
                var model = DirectDataSetWorkbookModel.CreateStreaming(new[] { sheet }, sheetOptions, styles);
                if (_archive == null && _format != ExcelFileFormat.Xls) {
                    if (_output.CanSeek) PrepareDestinationStreamForWrite(_output);
                    // XLSB parts keep the reproducible 1980 timestamp; XLSX parts are stamped with the creation time.
                    _archive = ExcelPackageArchive.Create(_position ?? _output,
                        _format == ExcelFileFormat.Xlsb ? new DateTime(1980, 1, 1) : null);
                }
                int rowCount;
                if (_format == ExcelFileFormat.Xlsx) {
                    rowCount = await DirectDataSetWorkbookWriter.WriteStreamingWorksheet(_archive!, model, rows, writeRow,
                        layout.AutoFitColumns.Any(enabled => enabled), _theme, cancellationToken).ConfigureAwait(false);
                } else {
                    _binary ??= new BinaryStreamingWorkbook(_format, _archive, sheetOptions, BinaryStreamingStyles.Get(
                        DirectDataSetWorkbookWriter.CreateNativeStreamingStylesXml(model, _theme),
                        DirectDataSetWorkbookWriter.CreateNativeStreamingTheme(_theme), _theme));
                    rowCount = await _binary.WriteTable(sheetName, names, rows, writeRow, cancellationToken).ConfigureAwait(false);
                }
                _sheets.Add(sheet);
                return new ExcelDataSetImportResult(sheetName, tableName,
                    layout.Range(names.Length, rowCount, sheetOptions.IncludeHeaderRow), rowCount, names.Length);
            } catch { _failed = true; throw; }
            finally { Volatile.Write(ref _busy, 0); }
        }

        internal void Abort() => _failed = true;

        public void Dispose() {
            if (_disposed) return;
            if (Interlocked.CompareExchange(ref _busy, 1, 0) != 0)
                throw new InvalidOperationException("Complete the current table before disposing the writer.");
            _disposed = true;
            try {
                try {
                    if (!_failed && _sheets.Count == 0)
                        throw new InvalidOperationException("Write at least one table before disposing the writer; a workbook needs a worksheet.");
                    if (!_failed) {
                        var model = DirectDataSetWorkbookModel.CreateStreaming(_sheets, _options, _styles);
                        if (_format == ExcelFileFormat.Xlsx) {
                            DirectDataSetWorkbookWriter.CompleteStreamingWorkbook(_archive!, model, _theme, _documentProperties);
                        }
                        else _binary!.Complete(_output, _sheets.Select(sheet => sheet.SheetName).ToArray());
                    }
                } finally { try { _archive?.Dispose(); } finally { _binary?.Dispose(); } }
                if (!_failed && _plainPackage != null) {
                    WriteEncryptedPackage(_plainPackage, _encryptedDestination!, _options);
                    // The temporary file is closed before it replaces the destination.
                    if (_path != null) _encryptedDestination!.Dispose();
                }
                if (!_failed && (!_leaveOpen || _stagedPath != null)) _output.Dispose();
                if (!_failed && _plainPackage == null && (_temporaryPath ?? _stagedPath) is string packagePath) {
                    if (_format == ExcelFileFormat.Xlsx) FinalizeStreamingFile(packagePath, _options);
                    else if (ChecksStreamingTemporaryBudget(_options.SaveOptions)) CheckStreamingTemporaryBudget(packagePath, _options.SaveOptions);
                }
                if (!_failed && _stagedDestination != null) {
                    EnsureWithinWriterLimit(new FileInfo(_stagedPath!).Length, _options);
                    if (_stagedDestination.CanSeek) PrepareDestinationStreamForWrite(_stagedDestination);
                    using var completed = File.OpenRead(_stagedPath!);
                    completed.CopyTo(_stagedDestination);
                }
                if (!_failed && _path != null) {
                    EnsureWithinWriterLimit(new FileInfo(_temporaryPath!).Length, _options);
                    OfficeFileCommit.CommitTemporaryFileAtomically(_temporaryPath!, _path, _conflict);
                }
            } catch when (_failed) {
                // A failed table has already reported its error. Closing the unfinished package is best effort.
            } finally {
                Cleanup(() => _position?.Dispose());
                if (!_leaveOpen || _stagedPath != null) Cleanup(_output.Dispose);
                if (!_leaveOpen && _stagedDestination != null) Cleanup(_stagedDestination.Dispose);
                if (_encryptedDestination != null && (_path != null || !_leaveOpen)) Cleanup(_encryptedDestination.Dispose);
                if (_stagedPath != null) Cleanup(() => File.Delete(_stagedPath));
                if (_temporaryPath != null) Cleanup(() => File.Delete(_temporaryPath));
            }

            if (!_failed) _options.OnReport?.Invoke(_path != null ? _saving.ToPath(_path, _sheets.Count) : _saving.ToStream(_format.ToString(), _sheets.Count));

            void Cleanup(Action cleanup) {
                try { cleanup(); }
                catch when (_failed) { }
            }
        }
    }
}

#pragma warning restore RS0026
