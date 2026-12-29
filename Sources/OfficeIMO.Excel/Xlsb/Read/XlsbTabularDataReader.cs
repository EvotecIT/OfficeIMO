using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Projection;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Package;
using System.Data.Common;
using System.Globalization;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Excel.Xlsb.Read {
    /// <summary>
    /// Forward-only BIFF12 worksheet reader that keeps one row of primitive values and never
    /// creates editable cells or an Open XML workbook projection.
    /// </summary>
    internal sealed partial class XlsbTabularDataReader : DbDataReader, IExcelStoredCellValues, IExcelStoredTextSource {
        private const int BrtRowHdr = 0;
        private const int BrtCellBlank = 1;
        private const int BrtCellRk = 2;
        private const int BrtCellError = 3;
        private const int BrtCellBool = 4;
        private const int BrtCellReal = 5;
        private const int BrtCellSt = 6;
        private const int BrtCellIsst = 7;
        private const int BrtFmlaString = 8;
        private const int BrtFmlaNum = 9;
        private const int BrtFmlaBool = 10;
        private const int BrtFmlaError = 11;
        private const int BrtCellRString = 62;
        private const int BrtBeginSheet = 129;
        private const int BrtEndSheet = 130;
        private const int BrtBeginSheetData = 145;
        private const int BrtEndSheetData = 146;
        private const int BrtWsDim = 148;

        private readonly XlsbRecordSliceReader _records;
        private readonly XlsbPooledPartStream _worksheetPart;
        private readonly IReadOnlyList<string> _sharedStrings;
        private readonly ExcelSerialDateStyle[] _dateStyles;
        private readonly bool _uses1904DateSystem;
        private readonly ExcelReaderOptions _options;
        private readonly XlsbImportOptions _limits;
        private readonly string[] _headers;
        private readonly Dictionary<string, int> _ordinals;
        private readonly XlsbTabularValueKind[] _kinds;
        private readonly double[] _numbers;
        private readonly bool[] _booleans;
        private readonly string?[] _strings;
        private readonly object?[] _customValues;
        private readonly bool[]? _storedValues;

        bool IExcelStoredCellValues.HasStoredValue(int ordinal) =>
            _storedValues?[ordinal] ?? !IsDBNull(ordinal);
        private readonly int _firstColumn;
        // Grows while a single-pass reader learns of later data rows.
        private int _lastDataRow;
        private readonly CancellationToken _cancellationToken;
        private CancellationToken _activeReadCancellationToken;
        private readonly XlsbLogicalRowReadBudget _logicalRowBudget;
        private readonly XlsbValidatedRowPlan? _validatedRowPlan;
        private bool _closed;
        private bool _hasPendingRow;
        private bool _hasCurrentRow;
        private bool _reachedEndSheetData;
        private readonly bool _hasRows;
        private int _pendingRowIndex;
        private int _nextLogicalRowIndex;
        private int _recordsSinceCancellationCheck;

        internal XlsbTabularDataReader(
            Stream worksheetPart,
            IReadOnlyList<string> sharedStrings,
            ExcelSerialDateStyle[] dateStyles,
            bool uses1904DateSystem,
            bool hasHeaderRow,
            ExcelReaderOptions options,
            XlsbImportOptions limits,
            XlsbRecordReadBudget recordBudget,
            XlsbCellReadBudget cellBudget,
            XlsbLogicalRowReadBudget logicalRowBudget,
            CancellationToken cancellationToken)
            : this(
                CreatePooledPart(worksheetPart, limits, cancellationToken),
                sharedStrings,
                dateStyles,
                uses1904DateSystem,
                hasHeaderRow,
                options,
                limits,
                recordBudget,
                cellBudget,
                logicalRowBudget,
                cancellationToken) {
        }

        internal XlsbTabularDataReader(
            XlsbPooledPartStream worksheetPart,
            IReadOnlyList<string> sharedStrings,
            ExcelSerialDateStyle[] dateStyles,
            bool uses1904DateSystem,
            bool hasHeaderRow,
            ExcelReaderOptions options,
            XlsbImportOptions limits,
            XlsbRecordReadBudget recordBudget,
            XlsbCellReadBudget cellBudget,
            XlsbLogicalRowReadBudget logicalRowBudget,
            CancellationToken cancellationToken,
            XlsbWorksheetDiscovery? prevalidated = null,
            XlsbSinglePassGate? singlePass = null) {
            _sharedStrings = sharedStrings ?? throw new ArgumentNullException(nameof(sharedStrings));
            _dateStyles = dateStyles ?? throw new ArgumentNullException(nameof(dateStyles));
            _uses1904DateSystem = uses1904DateSystem;
            _options = options ?? throw new ArgumentNullException(nameof(options));
            _limits = limits ?? throw new ArgumentNullException(nameof(limits));
            ArgumentNullException.ThrowIfNull(cellBudget);
            _logicalRowBudget = logicalRowBudget ?? throw new ArgumentNullException(nameof(logicalRowBudget));
            _cancellationToken = cancellationToken;
            _activeReadCancellationToken = cancellationToken;
            _sharedStringOwner = sharedStrings as XlsbSharedStringTable;
            ArgumentNullException.ThrowIfNull(worksheetPart);

            int actualFirstColumn = int.MaxValue;
            int actualLastColumn = -1;
            int actualFirstDataRow = -1;
            int actualLastDataRow = -1;
            try {
                AcquireSharedStringReference();
                if (singlePass != null) {
                    // Validation continues; rows are returned once it has proved them. The header row
                    // fixed the columns, so the schema equals the default reader's unless a later cell
                    // falls outside it, which the reader reports when it reaches that row.
                    _gate = singlePass;
                    actualFirstColumn = singlePass.HeaderFirstColumn;
                    actualLastColumn = singlePass.HeaderLastColumn;
                    actualFirstDataRow = singlePass.FirstDataRow;
                    actualLastDataRow = singlePass.LastDataRow;
                } else if (prevalidated is XlsbWorksheetDiscovery discovery) {
                    actualFirstColumn = discovery.FirstColumn;
                    actualLastColumn = discovery.LastColumn;
                    actualFirstDataRow = discovery.FirstDataRow;
                    actualLastDataRow = discovery.LastDataRow;
                    _validatedRowPlan = discovery.RowPlan;
                    _inlineTextFreeOfSurrogates = discovery.InlineTextFreeOfSurrogates;
                } else DiscoverDataColumns(
                    worksheetPart,
                    limits,
                    recordBudget,
                    cellBudget,
                    dateStyles,
                    sharedStrings.Count,
                    options.TreatDatesUsingNumberFormat,
                    options.UseCachedFormulaResult,
                    cancellationToken,
                    out actualFirstColumn,
                    out actualLastColumn,
                    out actualFirstDataRow,
                    out actualLastDataRow,
                    out _validatedRowPlan,
                    out _inlineTextFreeOfSurrogates);
            } catch {
                singlePass?.StopAndJoin();
                worksheetPart.Dispose();
                ReleaseSharedStringReference();
                throw;
            }

            // Discovery validates the complete immutable worksheet before the reader is exposed.
            // The delivery pass can therefore decode it without repeating those same checks.
            // A single-pass reader decodes only the prefix validation has proved so far.
            var records = new XlsbRecordSliceReader(
                worksheetPart.Buffer,
                limits.MaxRecordBytes,
                recordBudget ?? throw new ArgumentNullException(nameof(recordBudget)),
                singlePass?.ValidatedLength ?? worksheetPart.DataLength,
                consumeRecordBudget: false);
            _records = records;
            _worksheetPart = worksheetPart;
            _lastDataRow = actualLastDataRow;
            try {
                FindSheetData(
                    actualFirstDataRow,
                    out int dimensionFirstColumn,
                    out int dimensionLastColumn);
                Dictionary<int, string?>? headerValues = null;
                if (hasHeaderRow && _hasPendingRow) {
                    _logicalRowBudget.Consume();
                    int headerRowIndex = _pendingRowIndex;
                    headerValues = ReadHeaderRow();
                    if (_hasPendingRow && _pendingRowIndex <= headerRowIndex) {
                        throw new InvalidDataException(
                            $"The XLSB worksheet contains non-increasing row index {_pendingRowIndex} after header row {headerRowIndex}.");
                    }
                    _nextLogicalRowIndex = checked(headerRowIndex + 1);
                } else if (_hasPendingRow) {
                    _nextLogicalRowIndex = _pendingRowIndex;
                }

                _hasRows = _hasPendingRow;
                // A plain loop: LINQ Min and Max over the keys cost a cold read milliseconds of JIT time.
                int headerFirstColumn = int.MaxValue;
                int headerLastColumn = -1;
                if (headerValues != null) {
                    foreach (int column in headerValues.Keys) {
                        if (column < headerFirstColumn) headerFirstColumn = column;
                        if (column > headerLastColumn) headerLastColumn = column;
                    }
                }
                int firstColumn = dimensionLastColumn >= dimensionFirstColumn
                    ? dimensionFirstColumn
                    : int.MaxValue;
                if (headerFirstColumn != int.MaxValue) {
                    firstColumn = Math.Min(firstColumn, headerFirstColumn);
                }
                if (actualFirstColumn != int.MaxValue) {
                    firstColumn = Math.Min(firstColumn, actualFirstColumn);
                }
                if (firstColumn == int.MaxValue) {
                    firstColumn = 0;
                }

                int lastColumn = Math.Max(
                    headerLastColumn,
                    actualLastColumn);
                if (lastColumn < 0 && dimensionLastColumn >= dimensionFirstColumn) {
                    lastColumn = dimensionLastColumn;
                }
                _firstColumn = firstColumn;
                int fieldCount = lastColumn >= firstColumn
                    ? checked(lastColumn - firstColumn + 1)
                    : headerValues == null || headerValues.Count == 0
                        ? 0
                        : checked(headerLastColumn - firstColumn + 1);
                if (fieldCount > _options.MaxDataReaderColumns) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxDataReaderColumns", _options.MaxDataReaderColumns,
                        message: $"XLSB table column count {fieldCount} exceeds the configured limit of {_options.MaxDataReaderColumns}.");
                }

                _headers = ExcelHeaderNameHelper.BuildUniqueHeaders(
                    fieldCount,
                    ordinal => headerValues != null
                        && headerValues.TryGetValue(ordinal + _firstColumn, out string? value)
                            ? value
                            : null,
                    _options.NormalizeHeaders);
                _ordinals = new Dictionary<string, int>(_headers.Length, StringComparer.OrdinalIgnoreCase);
                for (int index = 0; index < _headers.Length; index++) {
                    _ordinals[_headers[index]] = index;
                }

                _kinds = new XlsbTabularValueKind[fieldCount];
                _numbers = new double[fieldCount];
                _booleans = new bool[fieldCount];
                _strings = new string?[fieldCount];
                _customValues = new object?[fieldCount];
                if (options.SkipEmptyMappedRows && options.CellValueConverter != null)
                    _storedValues = new bool[fieldCount];
                InitializeUtf8TextState();
                _columnTypes = CreateObjectColumnTypes(fieldCount);
                _schemaRows = _options.InferSchema
                    ? BufferSchemaRows()
                    : null;
            } catch {
                singlePass?.StopAndJoin();
                worksheetPart.Dispose();
                ReleaseSharedStringReference();
                throw;
            }
        }

        public override object this[int ordinal] => GetValue(ordinal);

        public override object this[string name] => GetValue(GetOrdinal(name));

        public override int Depth => 0;

        public override int FieldCount => _headers.Length;

        public override bool HasRows => _hasRows;

        public override bool IsClosed => _closed;

        public override int RecordsAffected => -1;

        public override bool Read() {
            ThrowIfClosed();
            _cancellationToken.ThrowIfCancellationRequested();
            // Between calls the active token is always the reader's own, so nothing needs restoring.
            return ReadNext();
        }

        public override Task<bool> ReadAsync(CancellationToken cancellationToken) {
            try {
                return Task.FromResult(ReadCore(cancellationToken));
            } catch (OperationCanceledException exception) when (exception.CancellationToken.IsCancellationRequested) {
                return Task.FromCanceled<bool>(exception.CancellationToken);
            } catch (Exception exception) {
                return Task.FromException<bool>(exception);
            }
        }

        private bool ReadCore(CancellationToken cancellationToken) {
            ThrowIfClosed();
            _cancellationToken.ThrowIfCancellationRequested();
            cancellationToken.ThrowIfCancellationRequested();
            _activeReadCancellationToken = cancellationToken;
            try {
                return ReadNext();
            } finally {
                _activeReadCancellationToken = _cancellationToken;
            }
        }

        private bool ReadNext() {
            _hasCurrentRow = false;
            if (_schemaRows != null && _schemaRowIndex < _schemaRows.Count) {
                LoadBufferedRow(_schemaRows[_schemaRowIndex++]);
                _hasCurrentRow = true;
                return true;
            }

            bool result = ReadSourceRow();
            ThrowIfReadCancellationRequested();
            return result;
        }

        private bool ReadSourceRow() {
            ResetRowState();
            if (!_hasPendingRow) {
                if (_reachedEndSheetData) {
                    // Checks after the last row, such as the closing sheet records, finish here.
                    _gate?.WaitForCompletion(_activeReadCancellationToken);
                    return false;
                }

                throw new InvalidDataException(
                    "The XLSB worksheet ended before the required BrtEndSheetData record.");
            }

            // Single-pass reading proves the pending row before it or the blank rows ahead of it are returned.
            if (_gate != null) PrepareStreamedRow(_pendingRowIndex);
            if (_options.CellValueConverter != null) {
                if (!UsesSparseRows) _customValues.AsSpan().Clear();
                _storedValues.AsSpan().Clear();
            }
            if (_nextLogicalRowIndex < _pendingRowIndex) {
                _logicalRowBudget.Consume();
                _nextLogicalRowIndex++;
                _hasCurrentRow = true;
                return true;
            }

            int currentRowIndex = _pendingRowIndex;
            _logicalRowBudget.Consume();
            _hasPendingRow = false;
            bool reachedRowBoundary = _options.CellValueConverter == null
                ? _validatedRowPlan != null && TryReadValidatedRowPlan(currentRowIndex) || ReadCurrentRowRecordsFast()
                : ReadCurrentRowRecordsConverted();

            if (!reachedRowBoundary) {
                throw new InvalidDataException(
                    "The XLSB worksheet ended before the required BrtEndSheetData record.");
            }

            _nextLogicalRowIndex = checked(currentRowIndex + 1);
            if (_hasPendingRow && _pendingRowIndex <= currentRowIndex) {
                throw new InvalidDataException(
                    $"The XLSB worksheet contains non-increasing row index {_pendingRowIndex} after row {currentRowIndex}.");
            }

            _hasCurrentRow = true;
            return true;
        }

        public override bool NextResult() => false;

        public override void Close() {
            if (_closed) {
                return;
            }

            _closed = true;
            ReleaseUtf8TextState();
            // Background validation and inflation still use the worksheet buffer until joined.
            _gate?.StopAndJoin();
            _worksheetPart.Dispose();
            ReleaseSharedStringReference();
            _schemaRows?.Clear();
        }

        protected override void Dispose(bool disposing) {
            if (disposing) {
                Close();
            }

            base.Dispose(disposing);
        }

        private void FindSheetData(
            int firstDataRow,
            out int firstColumn,
            out int lastColumn) {
            firstColumn = 0;
            lastColumn = -1;
            bool inSheetData = false;
            bool sawDimension = false;
            int futureDepth = 0;
            while (TryReadRecord(out XlsbRecordSlice record)) {
                CheckCancellation();
                if (!inSheetData && (futureDepth != 0 || record.Type == XlsbFutureRecord.BrtFRTBegin)) {
                    if (record.Type == XlsbFutureRecord.BrtFRTBegin) futureDepth++;
                    else if (record.Type == XlsbFutureRecord.BrtFRTEnd) futureDepth--;
                } else if (record.Type == BrtWsDim) {
                    if (sawDimension) {
                        throw new InvalidDataException(
                            "The XLSB worksheet contains more than one BrtWsDim record.");
                    }
                    if (inSheetData) {
                        throw new InvalidDataException(
                            "The XLSB worksheet contains a misplaced BrtWsDim record.");
                    }
                    sawDimension = true;
                    ReadWorksheetDimension(record, out firstColumn, out lastColumn);
                } else if (record.Type == BrtBeginSheetData) {
                    inSheetData = true;
                } else if (inSheetData && record.Type == BrtRowHdr) {
                    int rowIndex = ReadValidatedRowIndex(record);
                    if (rowIndex == firstDataRow) {
                        _pendingRowIndex = rowIndex;
                        _hasPendingRow = true;
                        return;
                    }
                } else if (inSheetData && record.Type == BrtEndSheetData) {
                    _reachedEndSheetData = true;
                    return;
                }
            }

            if (inSheetData) {
                throw new InvalidDataException(
                    "The XLSB worksheet ended before the required BrtEndSheetData record.");
            }
        }

        private Dictionary<int, string?> ReadHeaderRow() {
            var values = new Dictionary<int, string?>();
            _hasPendingRow = false;
            while (TryReadRecord(out XlsbRecordSlice record)) {
                CheckCancellation();
                if (record.Type == BrtRowHdr) {
                    if (TrySetPendingRow(record)) {
                        break;
                    }

                    continue;
                }

                if (record.Type == BrtEndSheetData) {
                    _reachedEndSheetData = true;
                    break;
                }

                if (!IsCellRecord(record.Type)) {
                    continue;
                }

                DecodedCell cell = DecodeCell(record);
                values[cell.Column] = CellToHeaderText(cell);
            }

            if (!_hasPendingRow && !_reachedEndSheetData) {
                throw new InvalidDataException(
                    "The XLSB worksheet ended before the required BrtEndSheetData record.");
            }

            return values;
        }

        private void StoreCell(XlsbRecordSlice record) {
            if (_options.CellValueConverter == null) {
                StoreCellFast(record);
                return;
            }

            DecodedCell cell = DecodeCell(record);
            int ordinal = cell.Column - _firstColumn;
            if (ordinal < 0 || ordinal >= FieldCount) {
                throw new InvalidDataException(
                    $"The XLSB row contains column {cell.Column} outside the schema established by its header or worksheet dimension.");
            }

            if (_storedValues != null) _storedValues[ordinal] = record.Type != BrtCellBlank;
            _kinds[ordinal] = cell.Kind;
            switch (cell.Kind) {
                case XlsbTabularValueKind.Text:
                case XlsbTabularValueKind.Error:
                    _strings[ordinal] = cell.Text;
                    break;
                case XlsbTabularValueKind.Number:
                case XlsbTabularValueKind.Date:
                case XlsbTabularValueKind.Time:
                    _numbers[ordinal] = cell.Number;
                    break;
                case XlsbTabularValueKind.Boolean:
                    _booleans[ordinal] = cell.Boolean;
                    break;
                case XlsbTabularValueKind.Custom:
                    _customValues[ordinal] = cell.CustomValue;
                    break;
            }
        }

        private DecodedCell DecodeCell(XlsbRecordSlice record) {
            var cursor = record.CreateCursor();
            int column = cursor.ReadInt32();
            uint styleIndex = cursor.ReadUInt32() & 0x00FFFFFFU;

            ExcelSerialDateStyle dateStyle = _options.TreatDatesUsingNumberFormat && styleIndex < _dateStyles.Length
                ? _dateStyles[styleIndex] : ExcelSerialDateStyle.None;
            DecodedCell cell;
            switch (record.Type) {
                case BrtCellBlank:
                    cell = new DecodedCell(column, XlsbTabularValueKind.Empty);
                    break;
                case BrtCellRk:
                    cell = NumericCell(column, BiffRkNumberReader.ReadRkNumber(cursor.ReadUInt32()), dateStyle);
                    break;
                case BrtCellError:
                    cell = new DecodedCell(column, XlsbTabularValueKind.Error) {
                        Text = BiffErrorValue.ToText(cursor.ReadByte())
                    };
                    break;
                case BrtCellBool:
                    cell = new DecodedCell(column, XlsbTabularValueKind.Boolean) {
                        Boolean = cursor.ReadByte() != 0
                    };
                    break;
                case BrtCellReal:
                    cell = NumericCell(column, cursor.ReadDouble(), dateStyle);
                    break;
                case BrtCellSt:
                    cell = new DecodedCell(column, XlsbTabularValueKind.Text) {
                        Text = cursor.ReadWideString(_limits.MaxStringCharacters)
                    };
                    break;
                case BrtCellIsst: {
                    uint sharedStringIndex = cursor.ReadUInt32();
                    cell = new DecodedCell(column, XlsbTabularValueKind.Text) {
                        Text = _sharedStrings[checked((int)sharedStringIndex)],
                        RawText = sharedStringIndex.ToString(CultureInfo.InvariantCulture)
                    };
                    break;
                }
                case BrtCellRString:
                    cursor.ReadByte();
                    cell = new DecodedCell(column, XlsbTabularValueKind.Text) {
                        Text = cursor.ReadWideString(_limits.MaxStringCharacters)
                    };
                    break;
                case BrtFmlaString:
                    cell = new DecodedCell(column, XlsbTabularValueKind.Text) {
                        Text = cursor.ReadWideString(_limits.MaxStringCharacters)
                    };
                    break;
                case BrtFmlaNum:
                    cell = NumericCell(column, cursor.ReadDouble(), dateStyle);
                    break;
                case BrtFmlaBool:
                    cell = new DecodedCell(column, XlsbTabularValueKind.Boolean) {
                        Boolean = cursor.ReadByte() != 0
                    };
                    break;
                case BrtFmlaError:
                    cell = new DecodedCell(column, XlsbTabularValueKind.Error) {
                        Text = BiffErrorValue.ToText(cursor.ReadByte())
                    };
                    break;
                default:
                    throw new InvalidOperationException($"Unsupported XLSB cell record type {record.Type}.");
            }

            return ApplyCellValueConverter(cell, styleIndex, record.Type);
        }

        // Runs for every numeric cell; a switch here was compiled as a separate call.
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static XlsbTabularValueKind NumericKind(ExcelSerialDateStyle style) =>
            style == ExcelSerialDateStyle.Calendar ? XlsbTabularValueKind.Date
            : style == ExcelSerialDateStyle.Time ? XlsbTabularValueKind.Time
            : XlsbTabularValueKind.Number;

        private static DecodedCell NumericCell(int column, double number, ExcelSerialDateStyle dateStyle) =>
            new(column, NumericKind(dateStyle)) {
                Number = number
            };

        private string? CellToHeaderText(DecodedCell cell) =>
            cell.Kind switch {
                XlsbTabularValueKind.Text or XlsbTabularValueKind.Error => cell.Text,
                XlsbTabularValueKind.Number => OfficeIMO.Core.Internal.OfficeRoundTripText.Format(cell.Number, _options.Culture),
                XlsbTabularValueKind.Boolean => cell.Boolean.ToString(),
                XlsbTabularValueKind.Date or XlsbTabularValueKind.Time => FormatDateOrSerial(cell.Number, cell.Kind == XlsbTabularValueKind.Date),
                XlsbTabularValueKind.Custom => OfficeIMO.OfficeRoundTripNumberText.FormatObject(cell.CustomValue, _options.Culture),
                _ => null
            };

        private DecodedCell ApplyCellValueConverter(
            DecodedCell cell,
            uint styleIndex,
            int recordType) {
            Func<ExcelCellContext, ExcelCellValue>? converter = _options.CellValueConverter;
            return converter == null ? cell : ConvertCell(converter, cell, styleIndex, recordType);
        }

        // The Open XML type hint stays out of the per-cell path, so a read without a converter does not
        // load the Open XML cell-value types.
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        private DecodedCell ConvertCell(
            Func<ExcelCellContext, ExcelCellValue> converter,
            DecodedCell cell,
            uint styleIndex,
            int recordType) {
            ExcelCellValueType? typeHint = cell.Kind switch {
                XlsbTabularValueKind.Number or XlsbTabularValueKind.Date or XlsbTabularValueKind.Time => ExcelCellValueType.Number,
                XlsbTabularValueKind.Boolean => ExcelCellValueType.Boolean,
                XlsbTabularValueKind.Error => ExcelCellValueType.Error,
                XlsbTabularValueKind.Text when recordType == BrtCellIsst => ExcelCellValueType.SharedString,
                XlsbTabularValueKind.Text => ExcelCellValueType.String,
                _ => null
            };
            string? rawText = cell.RawText ?? cell.Kind switch {
                XlsbTabularValueKind.Number or XlsbTabularValueKind.Date or XlsbTabularValueKind.Time =>
                    InvariantNumberText.GetExact(cell.Number),
                XlsbTabularValueKind.Boolean => cell.Boolean ? "1" : "0",
                XlsbTabularValueKind.Text or XlsbTabularValueKind.Error => cell.Text,
                _ => null
            };
            string? inlineText = cell.Kind == XlsbTabularValueKind.Text
                                 && recordType != BrtCellIsst
                ? cell.Text
                : null;
            ExcelCellValue converted = converter(
                new ExcelCellContext(
                    typeHint,
                    styleIndex,
                    rawText,
                    inlineText,
                    _options.Culture));
            return converted.Handled
                ? new DecodedCell(cell.Column, XlsbTabularValueKind.Custom) {
                    CustomValue = converted.Value
                }
                : cell;
        }

        /// <summary>Returns the date, or the serial number when no date represents it (Excel shows ####).</summary>
        private object ConvertDateOrSerial(double serial, bool calendarStyle) =>
            LegacyXlsDateSerialConverter.TryConvert(serial, _uses1904DateSystem, out DateTime value, calendarStyle) ? value : serial;

        private string FormatDateOrSerial(double serial, bool calendarStyle) =>
            LegacyXlsDateSerialConverter.TryConvert(serial, _uses1904DateSystem, out DateTime value, calendarStyle)
                ? value.ToString(_options.Culture)
                : OfficeIMO.Core.Internal.OfficeRoundTripText.Format(serial, _options.Culture);

        private DateTime ConvertDate(double serial, bool calendarStyle) {
            if (LegacyXlsDateSerialConverter.TryConvert(serial, _uses1904DateSystem, out DateTime value, calendarStyle)) {
                return value;
            }

            throw new InvalidCastException($"The XLSB numeric value '{serial}' is not a valid Excel date.");
        }

        private static bool TryConvertExcelNumberToDecimal(double number, out decimal value) {
            if (double.IsNaN(number) || double.IsInfinity(number)) {
                value = default;
                return false;
            }

            try {
                value = OfficeDecimalConversion.FromDouble(number);
                return true;
            } catch (OverflowException) {
                value = default;
                return false;
            }
        }

        private static bool IsCellRecord(int recordType) =>
            recordType is >= BrtCellBlank and <= BrtFmlaError or BrtCellRString;

        private static bool IsFormulaRecord(int recordType) =>
            recordType is >= BrtFmlaString and <= BrtFmlaError;

        private static void EnsureFormulaModeSupported(
            int recordType,
            bool useCachedFormulaResult) {
            if (!useCachedFormulaResult && IsFormulaRecord(recordType)) {
                throw new NotSupportedException(
                    "XLSB formula-token projection is not supported when cached formula results are disabled.");
            }
        }

        private bool TrySetPendingRow(XlsbRecordSlice record) {
            int rowIndex = ReadValidatedRowIndex(record);
            if (rowIndex > _lastDataRow && !IncludesStreamedRow(rowIndex)) {
                return false;
            }

            _pendingRowIndex = rowIndex;
            _hasPendingRow = true;
            return true;
        }

        private static int ReadValidatedRowIndex(XlsbRecordSlice record) =>
            checked((int)record.CreateCursor().ReadUInt32());

        private void CheckCancellation() {
            if (!CanCancelCurrentRead) {
                return;
            }

            _recordsSinceCancellationCheck++;
            if ((_recordsSinceCancellationCheck & 1023) == 0) {
                ThrowIfReadCancellationRequested();
            }
        }

        private bool CanCancelCurrentRead =>
            _cancellationToken.CanBeCanceled || _activeReadCancellationToken.CanBeCanceled;

        private void ThrowIfReadCancellationRequested() {
            _cancellationToken.ThrowIfCancellationRequested();
            if (_activeReadCancellationToken != _cancellationToken) {
                _activeReadCancellationToken.ThrowIfCancellationRequested();
            }
        }

        private static int ValidateRowHeader(
            XlsbRecordSlice record,
            int[] spanBounds,
            out int spanCount) {
            if (record.Size < 17) {
                throw new InvalidDataException(
                    $"The BrtRowHdr record at offset {record.RecordOffset} is truncated.");
            }
            if (spanBounds == null || spanBounds.Length < 32) {
                throw new ArgumentException(
                    "A row-span buffer must hold all 16 BIFF12 column spans.",
                    nameof(spanBounds));
            }

            ref byte payload = ref record.Bytes[record.PayloadOffset];
            uint rowIndex = Unsafe.ReadUnaligned<uint>(ref payload);
            byte extraFlags = Unsafe.Add(ref payload, 10);
            byte flags = Unsafe.Add(ref payload, 11);
            byte phoneticFlags = Unsafe.Add(ref payload, 12);
            uint declaredSpanCount = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref payload, 13));
            if (rowIndex >= ExcelA1.MaxRows
                || (extraFlags & 0xFC) != 0
                || (flags & 0x80) != 0
                || (phoneticFlags & 0xFE) != 0
                || declaredSpanCount > 16) {
                throw new InvalidDataException(
                    $"The BrtRowHdr record at offset {record.RecordOffset} contains invalid row metadata.");
            }
            if (record.Size != 17 + checked((int)declaredSpanCount * 8)) {
                throw new InvalidDataException(
                    $"The BrtRowHdr record at offset {record.RecordOffset} has an invalid column-span payload.");
            }

            int previousLast = -1;
            spanCount = checked((int)declaredSpanCount);
            for (int index = 0; index < spanCount; index++) {
                int spanOffset = 17 + index * 8;
                uint firstColumn = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref payload, spanOffset));
                uint lastColumn = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref payload, spanOffset + 4));
                if (firstColumn > lastColumn
                    || lastColumn >= ExcelA1.MaxColumns
                    || firstColumn / 1024U != lastColumn / 1024U
                    || firstColumn <= previousLast) {
                    throw new InvalidDataException(
                        $"The BrtRowHdr record at offset {record.RecordOffset} contains an invalid column span.");
                }
                int offset = index * 2;
                spanBounds[offset] = checked((int)firstColumn);
                spanBounds[offset + 1] = checked((int)lastColumn);
                previousLast = checked((int)lastColumn);
            }

            return checked((int)rowIndex);
        }

        private static long CopySegment<T>(
            T[] source,
            long dataOffset,
            T[]? destination,
            int destinationOffset,
            int length) {
            ArgumentOutOfRangeException.ThrowIfNegative(dataOffset);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(dataOffset, source.Length);

            int available = source.Length - checked((int)dataOffset);
            if (destination == null) {
                return source.Length;
            }

            int count = Math.Min(available, length);
            Array.Copy(source, checked((int)dataOffset), destination, destinationOffset, count);
            return count;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private void ValidateOrdinal(int ordinal) {
            if ((uint)ordinal >= (uint)_headers.Length) {
                ThrowOrdinalOutOfRange(ordinal);
            }
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private void ValidateReadableOrdinal(int ordinal) {
            if (_closed || (uint)ordinal >= (uint)_headers.Length || !_hasCurrentRow) {
                ThrowInvalidReadableOrdinal(ordinal);
            }
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private void ThrowInvalidReadableOrdinal(int ordinal) {
            ThrowIfClosed();
            ValidateOrdinal(ordinal);
            throw new InvalidOperationException("Read must be called before accessing values.");
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private void ThrowOrdinalOutOfRange(int ordinal) =>
            throw new IndexOutOfRangeException(
                $"Column ordinal {ordinal} is outside 0..{FieldCount - 1}.");

        private void ThrowIfClosed() {
            if (_closed) {
                throw new InvalidOperationException("The XLSB table reader is closed.");
            }
        }

        private Type GetValueType(int ordinal) =>
            _kinds[ordinal] switch {
                XlsbTabularValueKind.Text or XlsbTabularValueKind.Error => typeof(string),
                XlsbTabularValueKind.Number => _options.NumericAsDecimal
                    && TryConvertExcelNumberToDecimal(_numbers[ordinal], out _)
                        ? typeof(decimal)
                        : typeof(double),
                XlsbTabularValueKind.Boolean => typeof(bool),
                // A serial without a calendar date reads as its number, so it is sampled as one.
                XlsbTabularValueKind.Date or XlsbTabularValueKind.Time => LegacyXlsDateSerialConverter.CanConvert(
                    _numbers[ordinal], _uses1904DateSystem, _kinds[ordinal] == XlsbTabularValueKind.Date)
                        ? typeof(DateTime)
                        : typeof(double),
                XlsbTabularValueKind.Custom => IsMissingCustomValue(_customValues[ordinal])
                    ? typeof(object)
                    : _customValues[ordinal]!.GetType(),
                _ => typeof(object)
            };

        private static bool IsMissingCustomValue(object? value) =>
            value == null || ReferenceEquals(value, DBNull.Value);

        private object GetNumericValue(double number) {
            if (_options.NumericAsDecimal && TryConvertExcelNumberToDecimal(number, out decimal value)) {
                return value;
            }

            return number;
        }

        private enum XlsbTabularValueKind : byte {
            Empty,
            Text,
            Number,
            Boolean,
            Date,
            Error,
            Custom,
            Time
        }

        private struct DecodedCell {
            internal DecodedCell(int column, XlsbTabularValueKind kind) {
                Column = column;
                Kind = kind;
                Number = 0;
                Boolean = false;
                Text = null;
                RawText = null;
                CustomValue = null;
            }

            internal int Column { get; }

            internal XlsbTabularValueKind Kind { get; }

            internal double Number { get; set; }

            internal bool Boolean { get; set; }

            internal string? Text { get; set; }

            internal string? RawText { get; set; }

            internal object? CustomValue { get; set; }
        }
    }
}
