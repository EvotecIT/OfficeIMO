using System.Collections;
using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.LegacyXls.Projection;
using OfficeIMO.Excel.LegacyXls.Read;
using OfficeIMO.Excel.Xlsb.Read;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Package-owned ADO.NET projection for XLSX, XLSM, XLTX, XLTM, XLAM, XLSB, and BIFF8 XLS workbook worksheets.
    /// </summary>
    public sealed partial class ExcelWorkbookDataReader : DbDataReader, IDataReaderMappingMetadata, IDataReaderMappingErrorMetadata, IDataReaderFastValueSource {
        private readonly IReadOnlyList<SheetSelection> _sheets;
        private readonly IReadOnlyList<string> _sheetNames;
        private readonly Func<int, CancellationToken, DbDataReader> _openSheet;
        private IDisposable _owner;
        private readonly CultureInfo _culture;

        CultureInfo IDataReaderMappingMetadata.MappingCulture => _culture;

        IReadOnlyList<string>? IDataReaderMappingMetadata.MappingDateTimeFormats => null;
        Func<object, Type, CultureInfo, (bool ok, object? value)>? IDataReaderMappingMetadata.MappingTypeConverter => _typeConverter;
        bool IDataReaderMappingMetadata.RequireAllColumnsMapped => _requireAllColumnsMapped;
        DataMappingErrorValuePolicy IDataReaderMappingErrorMetadata.MappingErrorValuePolicy => _mappingErrorValuePolicy;
        IDataReaderFastValueSource? IDataReaderFastValueSource.FastValueSource =>
            (CurrentReader as IDataReaderFastValueSource)?.FastValueSource;
        bool IDataReaderFastValueSource.TryGetUtf8Value(int ordinal, out ArraySegment<byte> value) {
            if (CurrentReader is IDataReaderFastValueSource source) {
                return source.TryGetUtf8Value(ordinal, out value);
            }

            value = default;
            return false;
        }

        bool IDataReaderFastValueSource.TryGetInt64(int ordinal, out long value) {
            if (CurrentReader is IDataReaderFastValueSource source) {
                return source.TryGetInt64(ordinal, out value);
            }

            value = default;
            return false;
        }

        bool IDataReaderFastValueSource.TryGetDouble(int ordinal, out double value) {
            if (CurrentReader is IDataReaderFastValueSource source) {
                return source.TryGetDouble(ordinal, out value);
            }

            value = default;
            return false;
        }

        bool IDataReaderFastValueSource.TryGetDateTime(int ordinal, out DateTime value) {
            if (CurrentReader is IDataReaderFastValueSource source) {
                return source.TryGetDateTime(ordinal, out value);
            }

            value = default;
            return false;
        }

        private readonly Func<object, Type, CultureInfo, (bool ok, object? value)>? _typeConverter;
        private readonly bool _requireAllColumnsMapped;
        private readonly bool _skipEmptyMappedRows;
        private readonly DataMappingErrorValuePolicy _mappingErrorValuePolicy;
        private readonly CancellationToken _cancellationToken;
        private CancellationTokenSource? _currentSheetCancellationSource;
        private int _resultIndex;
        private bool _closed;

        private ExcelWorkbookDataReader(
            IReadOnlyList<SheetSelection> sheets,
            Func<int, CancellationToken, DbDataReader> openSheet,
            IDisposable owner,
            CultureInfo culture,
            Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
            bool requireAllColumnsMapped,
            bool skipEmptyMappedRows,
            DataMappingErrorValuePolicy mappingErrorValuePolicy,
            CancellationToken cancellationToken) {
            if (sheets.Count == 0) {
                owner.Dispose();
                throw new InvalidDataException("The workbook contains no readable worksheets.");
            }

            _sheets = sheets;
            var sheetNames = new string[sheets.Count];
            for (int index = 0; index < sheetNames.Length; index++) sheetNames[index] = sheets[index].Name;
            _sheetNames = sheetNames;
            _openSheet = openSheet;
            _owner = owner;
            _culture = culture;
            _typeConverter = typeConverter;
            _requireAllColumnsMapped = requireAllColumnsMapped;
            _skipEmptyMappedRows = skipEmptyMappedRows;
            _mappingErrorValuePolicy = mappingErrorValuePolicy;
            _cancellationToken = cancellationToken;

        }

        internal ExcelWorkbookDataReader OwnLifetime(IDisposable lifetime) {
            _owner = new CompositeOwner(_owner, lifetime);
            return this;
        }

        internal static ExcelWorkbookDataReader OpenOpenXml(string path, ExcelReaderOptions options) {
            if (CanUseNativeOpenXmlPath(options)
                && string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase)) {
                try {
                    return CreateNativeOpenXml(XlsxTabularWorkbook.Open(path, options), options, () => ExcelDocumentReader.Open(path, options));
                } catch (XlsxTabularFastPathNotSupportedException) {
                    // Unusual package and worksheet shapes retain the general workbook reader.
                }
            }

            return CreateOpenXml(ExcelDocumentReader.Open(path, options), options);
        }

        internal static IReadOnlyList<string> ReadSheetNames(string path, ExcelReaderOptions options) {
            options.CancellationToken.ThrowIfCancellationRequested();
            string extension = Path.GetExtension(path).ToLowerInvariant();
            IReadOnlyList<string> names = extension switch {
                ".xls" => LegacyXlsTabularWorkbook.ReadSheetNames(
                    path,
                    options,
                    options.CancellationToken),
                ".xlsb" => XlsbTabularWorkbook.ReadSheetNames(
                    path,
                    options,
                    options.CancellationToken),
                ".xlsx" or ".xlsm" or ".xltx" or ".xltm" or ".xlam" =>
                    ReadOpenXmlSheetNames(path, options),
                _ => throw new NotSupportedException(
                    "GetSheetNames supports .xlsx, .xlsm, .xltx, .xltm, .xlam, .xlsb, and .xls workbooks.")
            };
            options.CancellationToken.ThrowIfCancellationRequested();
            return names;
        }

        private static IReadOnlyList<string> ReadOpenXmlSheetNames(
            string path,
            ExcelReaderOptions options) {
            try {
                return XlsxTabularWorkbook.ReadSheetNames(path, options);
            } catch (XlsxTabularFastPathNotSupportedException) {
                // Unusual package metadata goes through the full package reader's validation without
                // opening any worksheet data stream.
                using ExcelDocumentReader owner = ExcelDocumentReader.Open(path, options);
                IReadOnlyList<string> names = owner.GetValidatedWorksheetNames();
                ValidateUniqueSheetNames(names, options.CancellationToken);
                return names;
            }
        }

        internal static ExcelWorkbookDataReader OpenOpenXml(byte[] bytes, ExcelReaderOptions options) {
            if (CanUseNativeOpenXmlPath(options)) {
                try {
                    return CreateNativeOpenXml(XlsxTabularWorkbook.Open(bytes, options), options, () => ExcelDocumentReader.Open(bytes, options));
                } catch (XlsxTabularFastPathNotSupportedException) {
                    // Unusual package and worksheet shapes retain the general workbook reader.
                }
            }

            return CreateOpenXml(ExcelDocumentReader.Open(bytes, options), options);
        }

        internal static ExcelWorkbookDataReader WrapOpenXml(ExcelDocumentReader owner, ExcelReaderOptions options) =>
            CreateOpenXml(owner, options);

        internal static ExcelWorkbookDataReader OpenBinary(string path, ExcelReaderOptions options) =>
            string.IsNullOrWhiteSpace(options.A1Range)
                ? CreateBinary(XlsbTabularWorkbook.Open(path, options, options.CancellationToken), options)
                : OpenProjectedBinary(path, options);

        internal static ExcelWorkbookDataReader OpenBinary(byte[] bytes, ExcelReaderOptions options) =>
            string.IsNullOrWhiteSpace(options.A1Range)
                ? CreateBinary(XlsbTabularWorkbook.Open(bytes, options, options.CancellationToken), options)
                : OpenProjectedBinary(bytes, options);

        private static ExcelWorkbookDataReader OpenProjectedBinary(string path, ExcelReaderOptions options) {
            options.CancellationToken.ThrowIfCancellationRequested();
            ExcelDocument document = ExcelDocument.Load(path, CreateProjectedBinaryLoadOptions(options));
            try {
                options.CancellationToken.ThrowIfCancellationRequested();
            } catch {
                document.Dispose();
                throw;
            }
            return WrapProjectedBinary(document, options);
        }

        private static ExcelWorkbookDataReader OpenProjectedBinary(byte[] bytes, ExcelReaderOptions options) {
            options.CancellationToken.ThrowIfCancellationRequested();
            using var stream = new MemoryStream(bytes, writable: false);
            ExcelDocument document = ExcelDocument.Load(stream, CreateProjectedBinaryLoadOptions(options));
            try {
                options.CancellationToken.ThrowIfCancellationRequested();
            } catch {
                document.Dispose();
                throw;
            }
            return WrapProjectedBinary(document, options);
        }

        private static ExcelLoadOptions CreateProjectedBinaryLoadOptions(ExcelReaderOptions options) =>
            new() {
                AccessMode = OfficeDocumentAccessMode.ReadOnly,
                PersistenceMode = OfficeDocumentPersistenceMode.Explicit,
                MaxInputBytes = options.MaxInputBytes,
                XlsbImportOptions = new OfficeIMO.Excel.Xlsb.XlsbImportOptions {
                    MaxPackageBytes = options.MaxInputBytes,
                    MaxWorksheets = options.MaxWorksheets,
                    MaxCells = options.MaxXlsbCells,
                    MaxLogicalRows = options.MaxXlsbLogicalRows,
                    MaxSharedStrings = options.MaxSharedStringItems,
                    MaxSharedStringItemCharacters = options.MaxSharedStringItemCharacters,
                    MaxSharedStringCharacters = options.MaxSharedStringCharacters,
                    ReportPreservedRecords = false,
                    CancellationToken = options.CancellationToken
                }
            };

        private static ExcelWorkbookDataReader WrapProjectedBinary(ExcelDocument document, ExcelReaderOptions options) {
            ExcelDocumentReader? readerOwner = null;
            try {
                readerOwner = document.CreateReader(options);
                return CreateOpenXml(readerOwner, options, document);
            } catch {
                if (readerOwner == null) {
                    document.Dispose();
                }
                throw;
            }
        }

        internal static ExcelWorkbookDataReader OpenLegacy(string path, ExcelReaderOptions options) {
            if (CanUseLegacyFastPath(options)) {
                try {
                    return CreateLegacy(
                        LegacyXlsTabularWorkbook.Open(path, options, options.CancellationToken),
                        options);
                } catch (LegacyXlsFastPathNotSupportedException) {
                    // Unsupported legacy variants retain the full import/projection path.
                } catch (InvalidDataException) when (Legacy.EarlyBiffWorkbook.IsSource(path, options.CancellationToken)) {
                    // Raw BIFF has no compound Workbook stream.
                }
            }

            options.CancellationToken.ThrowIfCancellationRequested();
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            byte[] bytes = ExcelReadLimitFailure.ReadInput(() => OfficeIMO.Core.Internal.OfficeStreamReader.ReadRemainingBytes(
                stream,
                options.CancellationToken,
                options.MaxInputBytes, Legacy.EarlyBiffWorkbook.ProbeLength, Legacy.EarlyBiffWorkbook.ProbeInputLimit),
                options.MaxInputBytes);
            return OpenLegacyCore(bytes, path, options);
        }

        internal static ExcelWorkbookDataReader OpenLegacy(byte[] bytes, ExcelReaderOptions options) {
            if (CanUseLegacyFastPath(options) && Legacy.EarlyBiffWorkbook.Identify(bytes) == null) {
                try {
                    return CreateLegacy(
                        LegacyXlsTabularWorkbook.Open(bytes, options, options.CancellationToken),
                        options);
                } catch (LegacyXlsFastPathNotSupportedException) {
                    // Unsupported legacy variants retain the full import/projection path.
                }
            }

            return OpenLegacyCore(bytes, sourcePath: null, options);
        }

        private static bool CanUseLegacyFastPath(ExcelReaderOptions options) =>
            string.IsNullOrWhiteSpace(options.A1Range)
            && options.CellValueConverter == null
            && options.UseCachedFormulaResult;

        private static ExcelWorkbookDataReader OpenLegacyCore(
            byte[] bytes,
            string? sourcePath,
            ExcelReaderOptions options) {
            if (CanReadEarlyBiffRows(options) && Legacy.EarlyBiffWorkbook.Identify(bytes) != null) {
                return OpenEarlyBiffRows(bytes, options);
            }
            LegacyXlsImportOptions importOptions = CreateLegacyImportOptions(options);
            ExcelDocument document = ExcelDocument.LoadLegacyXlsFromNormalFlow(
                bytes,
                readOnly: true,
                saveOnDispose: false,
                sourcePath,
                importOptions,
                workbook => ValidateLegacyFormulaProjection(workbook, options));
            if (!options.UseCachedFormulaResult && document.EarlyBiffImportReport?.Findings.Any(
                    finding => finding.Code == "early-biff-formula-cache") == true) {
                document.Dispose();
                throw new NotSupportedException("Early BIFF imports expose stored formula results only. Enable UseCachedFormulaResult.");
            }
            return CreateLegacy(document, options);
        }

        internal static void ValidateLegacyFormulaProjection(
            LegacyXlsWorkbook workbook,
            ExcelReaderOptions options) {
            if (options.UseCachedFormulaResult) {
                return;
            }

            options.CancellationToken.ThrowIfCancellationRequested();
            IReadOnlyList<SheetSelection> sheets = SelectSheets(
                workbook.Worksheets.Select(static worksheet => worksheet.Name).ToArray(),
                options);
            (int r1, int c1, int r2, int c2)? range = string.IsNullOrWhiteSpace(options.A1Range)
                ? null
                : ExcelA1.ParseRange(options.A1Range!);
            foreach (SheetSelection selection in sheets) {
                options.CancellationToken.ThrowIfCancellationRequested();
                LegacyXlsWorksheet worksheet = workbook.Worksheets[selection.WorkbookIndex];

                foreach (LegacyXlsCell cell in worksheet.Cells) {
                    options.CancellationToken.ThrowIfCancellationRequested();
                    if (range.HasValue
                        && (cell.Row < range.Value.r1
                            || cell.Row > range.Value.r2
                            || cell.Column < range.Value.c1
                            || cell.Column > range.Value.c2)) {
                        continue;
                    }
                    if (!cell.IsFormula
                        || (!string.IsNullOrWhiteSpace(cell.FormulaText)
                            && LegacyXlsWorkbookProjector.ShouldProjectFormula(workbook, cell.FormulaText!))) {
                        continue;
                    }

                    string reference = ExcelA1.CellReference(cell.Row, cell.Column);
                    throw new NotSupportedException(
                        $"Legacy XLS formula text cannot be projected for '{worksheet.Name}'!{reference}. " +
                        "UseCachedFormulaResult=false cannot return the cached value as ordinary data.");
                }
            }
        }

        internal static LegacyXlsImportOptions CreateLegacyImportOptions(ExcelReaderOptions options) =>
            new() {
                MaxInputBytes = options.MaxInputBytes > int.MaxValue
                    ? int.MaxValue
                    : checked((int)options.MaxInputBytes),
                CancellationToken = options.CancellationToken
            };

        private static ExcelWorkbookDataReader CreateLegacy(
            ExcelDocument document,
            ExcelReaderOptions options) {
            ExcelDocumentReader? readerOwner = null;
            try {
                options.CancellationToken.ThrowIfCancellationRequested();
                readerOwner = document.CreateReader(options);
                return CreateOpenXml(readerOwner, options, document);
            } catch {
                if (readerOwner == null) {
                    document.Dispose();
                }
                throw;
            }
        }

        private static ExcelWorkbookDataReader CreateOpenXml(
            ExcelDocumentReader owner,
            ExcelReaderOptions options,
            IDisposable? additionalOwner = null) {
            IDisposable lifetime = additionalOwner == null
                ? owner
                : new CompositeOwner(owner, additionalOwner);
            try {
                IReadOnlyList<string> availableSheets = owner.GetValidatedWorksheetNames();
                ValidateUniqueSheetNames(availableSheets, options.CancellationToken);
                IReadOnlyList<SheetSelection> sheets = SelectSheets(availableSheets, options);
                return new ExcelWorkbookDataReader(
                    sheets,
                    (index, cancellationToken) => OpenOpenXmlSheet(
                        owner,
                        sheets[index].Name,
                        options,
                        cancellationToken),
                    lifetime,
                    options.Culture,
                    options.TypeConverter,
                    options.StrictTypedMapping,
                    options.SkipEmptyMappedRows,
                    options.MappingErrorValuePolicy,
                    options.CancellationToken);
            } catch {
                lifetime.Dispose();
                throw;
            }
        }

        private static ExcelWorkbookDataReader CreateNativeOpenXml(
            XlsxTabularWorkbook owner,
            ExcelReaderOptions options, Func<ExcelDocumentReader> openFallback) {
            var lifetime = new NativeOpenXmlLifetime(owner, openFallback);
            try {
                ValidateUniqueSheetNames(owner.TableNames, options.CancellationToken);
                IReadOnlyList<SheetSelection> sheets = SelectSheets(owner.TableNames, options);
                return new ExcelWorkbookDataReader(
                    sheets,
                    (index, cancellationToken) => lifetime.OpenSheet(sheets[index].Name, options, cancellationToken),
                    lifetime,
                    options.Culture,
                    options.TypeConverter,
                    options.StrictTypedMapping,
                    options.SkipEmptyMappedRows,
                    options.MappingErrorValuePolicy,
                    options.CancellationToken);
            } catch {
                lifetime.Dispose();
                throw;
            }
        }

        private static bool CanUseNativeOpenXmlPath(ExcelReaderOptions options) =>
            options.CellValueConverter == null
            && (options.InferSchema || string.IsNullOrWhiteSpace(options.A1Range));

        private static DbDataReader OpenOpenXmlSheet(
            ExcelDocumentReader owner,
            string sheetName,
            ExcelReaderOptions options,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            ExcelSheetReader sheet = owner.GetSheet(sheetName);
            return string.IsNullOrWhiteSpace(options.A1Range)
                ? (DbDataReader)sheet.ReadUsedRangeAsDataReader(
                    headersInFirstRow: options.HasHeaderRow,
                    schemaSampleRows: options.InferSchema ? options.SchemaSampleRows : 0,
                    ct: cancellationToken)
                : (DbDataReader)sheet.ReadRangeAsDataReader(
                    options.A1Range!,
                    headersInFirstRow: options.HasHeaderRow,
                    chunkRows: Math.Min(ExcelSheetReader.DataReaderChunkRows, options.MaxDataReaderChunkRows),
                    schemaSampleRows: options.InferSchema ? options.SchemaSampleRows : 0,
                    ct: cancellationToken);
        }

        private static ExcelWorkbookDataReader CreateBinary(
            XlsbTabularWorkbook owner,
            ExcelReaderOptions options) {
            try {
                IReadOnlyList<SheetSelection> sheets = SelectSheets(owner.TableNames, options);
                return new ExcelWorkbookDataReader(
                    sheets,
                    (index, cancellationToken) => owner.OpenTable(
                        sheets[index].Name,
                        options.HasHeaderRow,
                        options,
                        cancellationToken),
                    owner,
                    options.Culture,
                    options.TypeConverter,
                    options.StrictTypedMapping,
                    options.SkipEmptyMappedRows,
                    options.MappingErrorValuePolicy,
                    options.CancellationToken);
            } catch {
                owner.Dispose();
                throw;
            }
        }

        private static ExcelWorkbookDataReader CreateLegacy(
            LegacyXlsTabularWorkbook owner,
            ExcelReaderOptions options) {
            try {
                IReadOnlyList<SheetSelection> sheets = SelectSheets(owner.TableNames, options);
                return new ExcelWorkbookDataReader(
                    sheets,
                    (index, cancellationToken) => owner.OpenTable(
                        sheets[index].Name,
                        options.HasHeaderRow,
                        options,
                        cancellationToken),
                    owner,
                    options.Culture,
                    options.TypeConverter,
                    options.StrictTypedMapping,
                    options.SkipEmptyMappedRows,
                    options.MappingErrorValuePolicy,
                    options.CancellationToken);
            } catch {
                owner.Dispose();
                throw;
            }
        }

        private static void ValidateUniqueSheetNames(
            IReadOnlyList<string> sheetNames,
            CancellationToken cancellationToken) {
            var uniqueNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string sheetName in sheetNames) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!uniqueNames.Add(sheetName)) {
                    throw new InvalidDataException(
                        $"The workbook contains duplicate worksheet name '{sheetName}' under case-insensitive matching.");
                }
            }
        }

        private static IReadOnlyList<SheetSelection> SelectSheets(
            IReadOnlyList<string> sheetNames,
            ExcelReaderOptions options) {
            if (!string.IsNullOrWhiteSpace(options.SheetName) && options.SheetIndex.HasValue) {
                throw new ArgumentException("SheetName and SheetIndex cannot be used together.", nameof(options));
            }
            if (options.SheetIndex.HasValue) {
                int selectedIndex = options.SheetIndex.Value;
                if (selectedIndex < 0 || selectedIndex >= sheetNames.Count) {
                    throw new ArgumentOutOfRangeException(nameof(options), $"Sheet index {selectedIndex} is outside the workbook worksheet range.");
                }
                return new[] { new SheetSelection(sheetNames[selectedIndex], selectedIndex) };
            }
            if (string.IsNullOrWhiteSpace(options.SheetName)) {
                var all = new SheetSelection[sheetNames.Count];
                for (int index = 0; index < all.Length; index++) all[index] = new SheetSelection(sheetNames[index], index);
                return all;
            }

            int matchIndex = -1;
            for (int index = 0; index < sheetNames.Count; index++) {
                if (string.Equals(sheetNames[index], options.SheetName, StringComparison.OrdinalIgnoreCase)) {
                    matchIndex = index;
                    break;
                }
            }
            if (matchIndex < 0) {
                throw new KeyNotFoundException($"Sheet '{options.SheetName}' was not found. The workbook has: {string.Join(", ", sheetNames)}.");
            }

            return new[] { new SheetSelection(sheetNames[matchIndex], matchIndex) };
        }

        private readonly record struct SheetSelection(string Name, int WorkbookIndex);

        /// <summary>Gets worksheet names exposed by this reader in workbook order.</summary>
        public IReadOnlyList<string> SheetNames => _sheetNames;

        /// <summary>Gets the zero-based workbook index of the current worksheet.</summary>
        public int CurrentSheetIndex => _sheets[_resultIndex].WorkbookIndex;

        /// <summary>Gets the zero-based index of the current reader result within <see cref="SheetNames"/>.</summary>
        public int CurrentResultIndex => _resultIndex;

        /// <summary>Gets the worksheet name for the current result.</summary>
        public string CurrentSheetName => _sheetNames[_resultIndex];

        /// <inheritdoc />

        public override bool NextResult() {
            return MoveNextResult(_cancellationToken);
        }

        private bool MoveNextResult(CancellationToken cancellationToken) {
            ThrowIfClosed();
            cancellationToken.ThrowIfCancellationRequested();
            if (_resultIndex + 1 >= _sheetNames.Count) {
                return false;
            }

            int nextResultIndex = _resultIndex + 1;
            // The current sheet's background reads share the package with the next sheet, so they end first.
            _activeReader?.Dispose();
            DbDataReader nextReader;
            try {
                nextReader = _openSheet(nextResultIndex, cancellationToken);
            } catch {
                CloseAfterSheetOpenFailure();
                throw;
            }

            _currentSheetCancellationSource?.Dispose();
            _currentSheetCancellationSource = null;
            CurrentReader = nextReader;
            _resultIndex = nextResultIndex;
            return true;
        }

        /// <inheritdoc />
        public override Task<bool> NextResultAsync(CancellationToken cancellationToken) =>
            NextResultAsyncCore(cancellationToken);

        private async Task<bool> NextResultAsyncCore(CancellationToken cancellationToken) {
            ThrowIfClosed();
            cancellationToken.ThrowIfCancellationRequested();
            _cancellationToken.ThrowIfCancellationRequested();
            if (_resultIndex + 1 >= _sheetNames.Count) {
                return false;
            }

            if (!cancellationToken.CanBeCanceled || cancellationToken == _cancellationToken) {
                return await Task.Run(
                        () => MoveNextResult(_cancellationToken),
                        _cancellationToken)
                    .ConfigureAwait(false);
            }

            CancellationTokenSource sheetCancellationSource = _cancellationToken.CanBeCanceled
                ? CancellationTokenSource.CreateLinkedTokenSource(_cancellationToken)
                : new CancellationTokenSource();
            CancellationTokenRegistration callerRegistration = cancellationToken.Register(
                static state => ((CancellationTokenSource)state!).Cancel(),
                sheetCancellationSource);
            DbDataReader? nextReader = null;

            try {
                int nextResultIndex = _resultIndex + 1;
                _activeReader?.Dispose();
                nextReader = await Task.Run(
                        () => _openSheet(nextResultIndex, sheetCancellationSource.Token),
                        sheetCancellationSource.Token)
                    .ConfigureAwait(false);

                callerRegistration.Dispose();
                cancellationToken.ThrowIfCancellationRequested();
                _cancellationToken.ThrowIfCancellationRequested();

                _currentSheetCancellationSource?.Dispose();
                CurrentReader = nextReader;
                _currentSheetCancellationSource = sheetCancellationSource;
                nextReader = null;
                _resultIndex = nextResultIndex;
                return true;
            } catch {
                callerRegistration.Dispose();
                nextReader?.Dispose();
                sheetCancellationSource.Dispose();
                CloseAfterSheetOpenFailure();
                throw;
            } finally {
                callerRegistration.Dispose();
            }
        }

        private CancellationTokenSource? CreateEffectiveCancellationToken(
            CancellationToken callerToken,
            out CancellationToken effectiveToken) {
            effectiveToken = callerToken;
            if (!_cancellationToken.CanBeCanceled) {
                return null;
            }
            if (!callerToken.CanBeCanceled) {
                effectiveToken = _cancellationToken;
                return null;
            }
            if (_cancellationToken == callerToken) {
                return null;
            }

            CancellationTokenSource linkedSource = CancellationTokenSource.CreateLinkedTokenSource(
                _cancellationToken,
                callerToken);
            effectiveToken = linkedSource.Token;
            return linkedSource;
        }

        private void CloseAfterSheetOpenFailure() {
            _closed = true;
            try {
                _activeReader?.Dispose();
            } catch {
                // Preserve the worksheet-open failure while attempting complete cleanup.
            }
            _currentSheetCancellationSource?.Dispose();
            _currentSheetCancellationSource = null;
            try {
                _owner.Dispose();
            } catch {
                // Preserve the worksheet-open failure while attempting complete cleanup.
            }
        }

        /// <inheritdoc />

        public override void Close() {
            if (_closed) {
                return;
            }

            _closed = true;
            try {
                _activeReader?.Dispose();
            } finally {
                try {
                    _currentSheetCancellationSource?.Dispose();
                    _currentSheetCancellationSource = null;
                } finally {
                    _owner.Dispose();
                }
            }
        }

        /// <inheritdoc />

        protected override void Dispose(bool disposing) {
            if (disposing) {
                Close();
            }
            base.Dispose(disposing);
        }

        /// <inheritdoc />

        public override object this[int ordinal] => CurrentReader[ordinal];
        /// <inheritdoc />
        public override object this[string name] => CurrentReader[name];
        /// <inheritdoc />
        public override int Depth => CurrentReader.Depth;
        // Hot members test for the sealed XLS and XLSB readers before the virtual call. A process that reads
        // several formats otherwise keeps the profile-guided devirtualization of the first one it tiered,
        // and every later format pays a failed guard and loses inlining on each cell.
        /// <inheritdoc />
        public override int FieldCount {
            get {
                DbDataReader reader = CurrentReader;
                if (reader is LegacyXlsTabularDataReader xls) return xls.FieldCount;
                if (reader is XlsbTabularDataReader xlsb) return xlsb.FieldCount;
                return reader.FieldCount;
            }
        }
        /// <inheritdoc />
        public override bool HasRows => CurrentReader.HasRows;
        /// <inheritdoc />
        public override bool IsClosed => _closed || _activeReader?.IsClosed == true;
        /// <inheritdoc />
        public override int RecordsAffected => CurrentReader.RecordsAffected;
        /// <inheritdoc />
        public override int VisibleFieldCount => CurrentReader.VisibleFieldCount;
        /// <inheritdoc />
        public override bool GetBoolean(int ordinal) {
            DbDataReader reader = CurrentReader;
            if (reader is LegacyXlsTabularDataReader xls) return xls.GetBoolean(ordinal);
            if (reader is XlsbTabularDataReader xlsb) return xlsb.GetBoolean(ordinal);
            return reader.GetBoolean(ordinal);
        }
        /// <inheritdoc />
        public override byte GetByte(int ordinal) => CurrentReader.GetByte(ordinal);
        /// <inheritdoc />
        public override long GetBytes(int ordinal, long dataOffset, byte[]? buffer, int bufferOffset, int length) =>
            CurrentReader.GetBytes(ordinal, dataOffset, buffer, bufferOffset, length);
        /// <inheritdoc />
        public override char GetChar(int ordinal) => CurrentReader.GetChar(ordinal);
        /// <inheritdoc />
        public override long GetChars(int ordinal, long dataOffset, char[]? buffer, int bufferOffset, int length) =>
            CurrentReader.GetChars(ordinal, dataOffset, buffer, bufferOffset, length);
        /// <inheritdoc />
        public override string GetDataTypeName(int ordinal) => CurrentReader.GetDataTypeName(ordinal);
        /// <inheritdoc />
        public override DateTime GetDateTime(int ordinal) {
            DbDataReader reader = CurrentReader;
            if (reader is LegacyXlsTabularDataReader xls) return xls.GetDateTime(ordinal);
            if (reader is XlsbTabularDataReader xlsb) return xlsb.GetDateTime(ordinal);
            return reader.GetDateTime(ordinal);
        }
        /// <inheritdoc />
        public override decimal GetDecimal(int ordinal) {
            DbDataReader reader = CurrentReader;
            if (reader is LegacyXlsTabularDataReader xls) return xls.GetDecimal(ordinal);
            if (reader is XlsbTabularDataReader xlsb) return xlsb.GetDecimal(ordinal);
            return reader.GetDecimal(ordinal);
        }
        /// <inheritdoc />
        public override double GetDouble(int ordinal) {
            DbDataReader reader = CurrentReader;
            if (reader is LegacyXlsTabularDataReader xls) return xls.GetDouble(ordinal);
            if (reader is XlsbTabularDataReader xlsb) return xlsb.GetDouble(ordinal);
            return reader.GetDouble(ordinal);
        }
        /// <inheritdoc />
        public override IEnumerator GetEnumerator() => CurrentReader.GetEnumerator();
        /// <inheritdoc />
#if NET8_0_OR_GREATER
        [return: DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)]
#endif
        public override Type GetFieldType(int ordinal) => CurrentReader.GetFieldType(ordinal);

        /// <inheritdoc />

        public override T GetFieldValue<T>(int ordinal) {
            Type destinationType = Nullable.GetUnderlyingType(typeof(T)) ?? typeof(T);
            if (destinationType == typeof(string)) return (T)(object)GetString(ordinal);
            if (destinationType == typeof(bool)) return (T)(object)GetBoolean(ordinal);
            if (destinationType == typeof(byte)) return (T)(object)GetByte(ordinal);
            if (destinationType == typeof(short)) return (T)(object)GetInt16(ordinal);
            if (destinationType == typeof(int)) return (T)(object)GetInt32(ordinal);
            if (destinationType == typeof(long)) return (T)(object)GetInt64(ordinal);
            if (destinationType == typeof(float)) return (T)(object)GetFloat(ordinal);
            if (destinationType == typeof(double)) return (T)(object)GetDouble(ordinal);
            if (destinationType == typeof(decimal)) return (T)(object)GetDecimal(ordinal);
            if (destinationType == typeof(DateTime)) return (T)(object)GetDateTime(ordinal);
            if (destinationType == typeof(TimeSpan) || destinationType == typeof(DateTimeOffset)
#if NET6_0_OR_GREATER
                || destinationType == typeof(DateOnly) || destinationType == typeof(TimeOnly)
#endif
                ) {
                // Durations come from the cell's serial and dates from the workbook's date system, as in typed mapping.
                object? sourceValue = IsDBNull(ordinal) ? null : DataReaderMappingValue.Read(this, ordinal, destinationType);
                return DataValueConverter.ConvertTo<T>(
                    sourceValue,
                    _culture,
                    errorValuePolicy: _mappingErrorValuePolicy)!;
            }
            if (destinationType == typeof(Guid)) return (T)(object)GetGuid(ordinal);

            object value = GetValue(ordinal);
            if (value is T typed) {
                return typed;
            }

            return (T)OfficeDecimalConversion.ChangeType(value, destinationType, _culture)!;
        }

        /// <inheritdoc />

        public override float GetFloat(int ordinal) => CurrentReader.GetFloat(ordinal);
        /// <inheritdoc />
        public override Guid GetGuid(int ordinal) => CurrentReader.GetGuid(ordinal);
        /// <inheritdoc />
        public override short GetInt16(int ordinal) => CurrentReader.GetInt16(ordinal);
        /// <inheritdoc />
        public override int GetInt32(int ordinal) {
            DbDataReader reader = CurrentReader;
            if (reader is LegacyXlsTabularDataReader xls) return xls.GetInt32(ordinal);
            if (reader is XlsbTabularDataReader xlsb) return xlsb.GetInt32(ordinal);
            return reader.GetInt32(ordinal);
        }
        /// <inheritdoc />
        public override long GetInt64(int ordinal) {
            DbDataReader reader = CurrentReader;
            if (reader is LegacyXlsTabularDataReader xls) return xls.GetInt64(ordinal);
            if (reader is XlsbTabularDataReader xlsb) return xlsb.GetInt64(ordinal);
            return reader.GetInt64(ordinal);
        }
        /// <inheritdoc />
        public override string GetName(int ordinal) => CurrentReader.GetName(ordinal);
        /// <inheritdoc />
        public override int GetOrdinal(string name) => CurrentReader.GetOrdinal(name);
        /// <inheritdoc />
        public override string GetString(int ordinal) {
            DbDataReader reader = CurrentReader;
            if (reader is LegacyXlsTabularDataReader xls) return xls.GetString(ordinal);
            if (reader is XlsbTabularDataReader xlsb) return xlsb.GetString(ordinal);
            return reader.GetString(ordinal);
        }
        /// <summary>
        /// Returns the field's text as the workbook stores it, without number formats, culture or type conversion.
        /// </summary>
        /// <remarks>
        /// Worksheet XML (XLSX, XLSM, XLTX, XLTM, XLAM) returns shared-string and inline text, and the raw value text
        /// of numbers, dates (their serial number, such as <c>45279</c>), booleans (<c>1</c> or <c>0</c>), errors
        /// and cached formula results. A formula without a cached result, and a blank or missing cell, return an empty
        /// string. XLSB and XLS store numbers and dates as binary values, so those return round-trip invariant text.
        /// Rows the reader holds as converted values, the rows replayed after schema inference and short
        /// <see cref="ExcelReaderOptions.A1Range"/> reads, return the converted value in that same invariant form,
        /// which matches the stored text whenever the file stores numbers in their shortest form, as Excel does;
        /// a formula without a cached result returns its formula text there.
        /// Unlike <see cref="GetString(int)"/>, this never parses or formats a number or date, so it allocates
        /// only the returned text.
        /// </remarks>
        /// <param name="ordinal">The zero-based field ordinal.</param>
        /// <returns>The stored text, or an empty string when the cell stores no value.</returns>
        /// <exception cref="IndexOutOfRangeException">The ordinal is outside the reader's fields.</exception>
        /// <exception cref="InvalidOperationException">The reader is closed or is not positioned on a row.</exception>
        public string GetStoredText(int ordinal) {
            ThrowIfClosed();
            return CurrentReader is IExcelStoredTextSource source
                ? source.GetStoredText(ordinal)
                : throw new NotSupportedException("The worksheet reader does not expose stored text.");
        }

        /// <inheritdoc />
        public override object GetValue(int ordinal) {
            DbDataReader reader = CurrentReader;
            if (reader is LegacyXlsTabularDataReader xls) return xls.GetValue(ordinal);
            if (reader is XlsbTabularDataReader xlsb) return xlsb.GetValue(ordinal);
            return reader.GetValue(ordinal);
        }
        /// <inheritdoc />
        public override int GetValues(object[] values) => CurrentReader.GetValues(values);
        /// <inheritdoc />
        public override bool IsDBNull(int ordinal) {
            DbDataReader reader = CurrentReader;
            if (reader is LegacyXlsTabularDataReader xls) return xls.IsDBNull(ordinal);
            if (reader is XlsbTabularDataReader xlsb) return xlsb.IsDBNull(ordinal);
            return reader.IsDBNull(ordinal);
        }
        /// <inheritdoc />
        // Read stays a plain forward: called once per row, it must stay small enough to inline for XLSX.
        public override bool Read() => CurrentReader.Read();
        /// <inheritdoc />
        public override async Task<bool> ReadAsync(CancellationToken cancellationToken) {
            ThrowIfClosed();
            CancellationTokenSource? linkedSource = CreateEffectiveCancellationToken(
                cancellationToken,
                out CancellationToken effectiveToken);
            try {
                effectiveToken.ThrowIfCancellationRequested();
                return await GetCurrentReader(effectiveToken).ReadAsync(effectiveToken).ConfigureAwait(false);
            } finally {
                linkedSource?.Dispose();
            }
        }
        /// <inheritdoc />
        public override DataTable? GetSchemaTable() => CurrentReader.GetSchemaTable();

        private void ThrowIfClosed() {
            if (IsClosed) {
                throw new InvalidOperationException("The Excel data reader is closed.");
            }
        }

        private sealed class CompositeOwner : IDisposable {
            private IDisposable? _primary;
            private IDisposable? _secondary;

            internal CompositeOwner(IDisposable primary, IDisposable secondary) {
                _primary = primary;
                _secondary = secondary;
            }

            public void Dispose() {
                IDisposable? primary = Interlocked.Exchange(ref _primary, null);
                IDisposable? secondary = Interlocked.Exchange(ref _secondary, null);
                try {
                    primary?.Dispose();
                } finally {
                    secondary?.Dispose();
                }
            }
        }
    }
}
