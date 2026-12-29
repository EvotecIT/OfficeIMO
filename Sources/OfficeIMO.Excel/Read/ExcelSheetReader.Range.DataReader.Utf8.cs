using System.Buffers;
using System.Buffers.Text;
using System.Globalization;
using System.Net;
using System.Runtime.CompilerServices;
using System.Text;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        private sealed partial class ExcelUtf8RangeRowSource : IDisposable {
            private const int InitialBufferSize = 64 * 1024;
            private const int MaximumBufferSize = 256 * 1024 * 1024;
            private const int MaximumIndexedCells = 1_000_000;
            private const int StringCacheSize = 256;
            private const int MaximumCachedStringBytes = 256;
            private const int StringCacheSampleSize = 512;
            private const byte DateStyleCellKindFlag = 0x80;
            private const byte CalendarStyleCellKindFlag = 0x40;
            private const byte DisplayFormatCellKindFlag = 0x20;
            private const byte CellKindMask = 0x1F;
            private const int SharedStringIndexValueLength = -2;

            private readonly ExcelSheetReader _owner;
            private readonly ExcelReaderOptions _options;
            private int _firstColumn;
            private int _fieldCount;
            private Utf8StringCacheEntry[]? _stringCache;
            private readonly ExcelValueBoxCache _boxes = new ExcelValueBoxCache();
            private int _stringCacheLookups;
            private int _stringCacheHits;
            private int _stringCacheBypassRemaining;
            private byte[]? _buffer;
            private int[]? _rowIndexes;
            private int[]? _valueStarts;
            private int[]? _valueLengths;
            private int[]? _formulaStarts;
            private int[]? _formulaLengths;
            private byte[]? _cellKinds;
            private int _length;
            private int _rowCount;
            private int _rowCursor;
            private int _currentRowOffset = -1;
            private int _minimumCellRow = int.MaxValue;
            private int _maximumCellRow;
            private int _minimumCellColumn = int.MaxValue;
            private int _maximumCellColumn;
            private int _sheetDataContentStart = -1;
            private int _sheetDataEndTagStart = -1;
            private int _repeatedRowSuffixStart = -1;
            private int _repeatedRowSuffixLength;
            private bool _repeatedRowIsEmpty;
            private bool _sheetDataSupportsFastValidation = true;
            private bool _cellsFitWithinRange = true;
            private bool _parseFailed;
            private bool _disposed;
            // This proof travels with this exact owned buffer, never with a pooled-array identity.
            private bool _validatedIndexedXml;

            private ExcelUtf8RangeRowSource(
                ExcelSheetReader owner,
                byte[] buffer,
                int length) {
                _owner = owner;
                _options = owner._opt;
                _buffer = buffer;
                _length = length;
            }

            private ExcelUtf8RangeRowSource(
                ExcelSheetReader owner,
                byte[] buffer,
                int length,
                int firstRow,
                int lastRow,
                int firstColumn,
                int fieldCount)
                : this(owner, buffer, length) {
                InitializeRange(firstRow, lastRow, firstColumn, fieldCount);
            }

            private void InitializeRange(
                int firstRow,
                int lastRow,
                int firstColumn,
                int fieldCount) {
                _firstColumn = firstColumn;
                _fieldCount = fieldCount;

                int rowCapacity = Math.Max(16, Math.Min(lastRow - firstRow + 1, 4096));
                _rowIndexes = ExcelArrayPool.RentInts(rowCapacity);
                int cellRows = InitializeCellWindow(rowCapacity, (long)lastRow - firstRow + 1, fieldCount);
                int cellCapacity = checked(cellRows * fieldCount);
                _valueStarts = ExcelArrayPool.RentInts(cellCapacity);
                _valueLengths = ExcelArrayPool.RentInts(cellCapacity);
                _cellKinds = ExcelArrayPool.RentBytes(cellCapacity);
            }

            internal static bool TryCreateForUsedRange(
                ExcelSheetReader owner,
                CancellationToken ct,
                out ExcelUtf8RangeRowSource? source,
                out int declaredFirstColumn) {
                source = null;
                declaredFirstColumn = 0;
                if (owner._opt.CellValueConverter != null || owner._opt.DisplayText?.HasTextFormats == true) {
                    return false;
                }

                if (TryCreateStreamingUsedRange(owner, ct, out source, out declaredFirstColumn)) return true;
                if (TryCreateRowBatchUsedRange(owner, ct, out source, out declaredFirstColumn)) return true;
                if (TryCreateWindowedUsedRange(owner, ct, out source, out declaredFirstColumn)) return true;
                byte[]? buffer = null;
                bool validatedIndexedXml = false;
                try {
                    if (TryCreatePipelinedUsedRange(owner, ct, out source, out declaredFirstColumn, out buffer, out int length)) {
                        if (source != null) return true;
                    } else if (!TryRentWorksheetBuffer(owner, ct, out buffer, out length, out validatedIndexedXml)) {
                        return false;
                    }

                    var candidate = new ExcelUtf8RangeRowSource(owner, buffer!, length) { _validatedIndexedXml = validatedIndexedXml };
                    buffer = null;
                    try {
                        if (!candidate.TryPrepareUsedRange(ct, allowUnknownRows: false, out declaredFirstColumn)) {
                            candidate.Dispose();
                            return false;
                        }

                        ct.ThrowIfCancellationRequested();
                        source = candidate;
                        return true;
                    } catch {
                        candidate.Dispose();
                        throw;
                    }
                } finally {
                    if (buffer != null) {
                        OpenXmlPartBufferPool.Return(buffer);
                    }
                }
            }

            internal static bool TryCreate(
                ExcelSheetReader owner,
                int firstRow,
                int lastRow,
                int firstColumn,
                int fieldCount,
                CancellationToken ct,
                out ExcelUtf8RangeRowSource? source) {
                source = null;
                if (owner._opt.CellValueConverter != null
                    // Text cells are indexed without their style, which these formats need.
                    || owner._opt.DisplayText?.HasTextFormats == true
                    || fieldCount > owner._opt.MaxDataReaderBufferedCells
                    || owner._opt.MaxDataReaderChunkRows <= 0) {
                    return false;
                }

                byte[]? buffer = null;
                try {
                    if (!TryRentWorksheetBuffer(owner, ct, out buffer, out int length, out bool validatedIndexedXml)) {
                        return false;
                    }

                    var candidate = new ExcelUtf8RangeRowSource(
                        owner,
                        buffer!,
                        length,
                        firstRow,
                        lastRow,
                        firstColumn,
                        fieldCount) { _validatedIndexedXml = validatedIndexedXml };
                    buffer = null;
                    try {
                        if (!candidate.TryIndexRows(firstRow, lastRow, ct)) {
                            candidate.Dispose();
                            return false;
                        }

                        if (!candidate._validatedIndexedXml && !candidate.IsCanonicalWorksheetXmlFullyValidated(ct)
                            && !candidate.ValidateBufferedWorksheetXml(ct)) {
                            candidate.Dispose();
                            return false;
                        }

                        ct.ThrowIfCancellationRequested();
                        candidate._mappingRowsQualified = true;
                        source = candidate;
                        return true;
                    } catch {
                        candidate.Dispose();
                        throw;
                    }
                } finally {
                    if (buffer != null) {
                        OpenXmlPartBufferPool.Return(buffer);
                    }
                }
            }

            private static bool TryRentWorksheetBuffer(
                ExcelSheetReader owner,
                CancellationToken ct,
                out byte[]? buffer,
                out int length,
                out bool validatedIndexedXml) {
                validatedIndexedXml = false;
                ct.ThrowIfCancellationRequested();
                // A known oversized part cannot become indexable through the package
                // stream. Avoid inflating and growing a buffer only to discard it.
                if (owner._partBufferReader != null
                    && owner._partBufferReader.TryGetLength(owner._worksheetPartName, out long declaredLength)
                    && declaredLength >= 0) {
                    if (declaredLength > MaximumBufferSize) {
                        buffer = null;
                        length = 0;
                        return false;
                    }
                    // Reject non-UTF-8 input before renting a worksheet-sized buffer.
                    // Accepted input continues on the same ZIP stream and still receives
                    // complete length, XML, and value validation before publication.
                    if (owner._package != null) {
                        return owner._package.TryReadWorksheet(owner._partBufferReader, owner._worksheetPartName,
                            MaximumBufferSize, owner._opt, ct, out buffer, out length, out validatedIndexedXml);
                    }
                    return owner._partBufferReader.TryRead(owner._worksheetPartName,
                        MaximumBufferSize, ct, out buffer, out length, out validatedIndexedXml, CanBufferUtf8WorksheetPrefix);
                }

                owner.RequireGeneralProjection();
                using var stream = owner.OpenReaderWorksheetStream(default);
                RewindWorksheetStream(stream);
                return TryReadWorksheetBuffer(stream, ct, out buffer, out length);
            }

            internal bool SelectRow(int rowIndex, CancellationToken lifetimeCt, CancellationToken readCt) {
                EnsureNotDisposed();
                if (UsesRowBatches) return SelectBatchRow(rowIndex, readCt);
                int rowCount = _streaming ? WaitForStreamRow(rowIndex, readCt) : _rowCount;
                while (_rowCursor < rowCount && _rowIndexes![_rowCursor] < rowIndex) {
                    _rowCursor++;
                }

                if (_rowCursor >= rowCount || _rowIndexes![_rowCursor] != rowIndex) {
                    return false;
                }

                _currentRowOffset = UsesCellWindow
                    ? SelectCellWindowRow(_rowCursor, lifetimeCt, readCt)
                    : checked(_rowCursor * _fieldCount + _mappingMetadataOffset);
                _selectedPhysicalRow = _rowCursor;
                _rowCursor++;
                return true;
            }

            /// <summary>Whether <see cref="TryGetUsedBounds"/> gives the declared dimension instead of the cells' own bounds.</summary>
            internal bool BoundsAreDeclared => _streaming || UsesRowBatches;

            // Single-pass reading proves the declared range at the end of the sheet instead.
            internal bool CellsFitWithinRange => _streaming || UsesRowBatches || _cellsFitWithinRange;

            internal bool IsNull(int ordinal) {
                EnsureNotDisposed();
                int cellIndex = _currentRowOffset + ordinal;
                Utf8CellKind cellKind = (Utf8CellKind)(_cellKinds![cellIndex] & CellKindMask);
                if (cellKind == Utf8CellKind.Missing) {
                    return true;
                }

                bool useFormula = _formulaLengths != null
                    && _formulaLengths[cellIndex] >= 0
                    && (!_options.UseCachedFormulaResult
                        || (_valueLengths![cellIndex] < 0
                            && _valueLengths[cellIndex] != SharedStringIndexValueLength));
                int length = useFormula ? _formulaLengths![cellIndex] : _valueLengths![cellIndex];
                return !useFormula
                    && cellKind == Utf8CellKind.SharedString
                    && length == SharedStringIndexValueLength
                        ? false
                        : length < 0;
            }

            internal bool TryGetUtf8Value(int ordinal, out ArraySegment<byte> result) {
                EnsureNotDisposed();
                int cellIndex = _currentRowOffset + ordinal;
                Utf8CellKind cellKind = (Utf8CellKind)(_cellKinds![cellIndex] & CellKindMask);
                if (cellKind == Utf8CellKind.Missing) {
                    result = default;
                    return false;
                }

                bool useFormula = _formulaLengths != null
                    && _formulaLengths[cellIndex] >= 0
                    && (!_options.UseCachedFormulaResult
                        || (_valueLengths![cellIndex] < 0
                            && _valueLengths[cellIndex] != SharedStringIndexValueLength));
                int start = useFormula ? _formulaStarts![cellIndex] : _valueStarts![cellIndex];
                int length = useFormula ? _formulaLengths![cellIndex] : _valueLengths![cellIndex];
                if (!useFormula
                    && cellKind == Utf8CellKind.SharedString
                    && length == SharedStringIndexValueLength) {
                    return _owner.TryGetSharedStringUtf8(start, out result);
                }
                if (useFormula || length < 0) {
                    result = default;
                    return false;
                }

                ReadOnlySpan<byte> value = _buffer!.AsSpan(start, length);
                if (cellKind == Utf8CellKind.SharedString) {
                    if (TryParseInt32(value, out int sharedStringIndex)) {
                        return _owner.TryGetSharedStringUtf8(sharedStringIndex, out result);
                    }

                    result = default;
                    return false;
                }
                if ((cellKind == Utf8CellKind.String
                        || cellKind == Utf8CellKind.InlineString
                        || cellKind == Utf8CellKind.Error)
                    && value.IndexOf((byte)'&') < 0
                    && value.IndexOf((byte)'\r') < 0
                    && !Utilities.ExcelSanitizer.HasXStringEscape(value)) {
                    result = new ArraySegment<byte>(_buffer!, start, length);
                    return true;
                }

                result = default;
                return false;
            }

            internal bool TryGetUsedBounds(
                out int firstRow,
                out int firstColumn,
                out int lastRow,
                out int lastColumn) {
                if (TryGetStreamingBounds(out firstRow, out firstColumn, out lastRow, out lastColumn)) return true;
                if (TryGetRowBatchBounds(out firstRow, out firstColumn, out lastRow, out lastColumn)) return true;
                firstRow = _minimumCellRow;
                firstColumn = _minimumCellColumn;
                lastRow = _maximumCellRow;
                lastColumn = _maximumCellColumn;
                return firstRow > 0 && lastRow >= firstRow && lastRow <= ExcelA1.MaxRows
                    && firstColumn > 0 && lastColumn >= firstColumn && lastColumn <= ExcelA1.MaxColumns;
            }

            /// <summary>
            /// The stored text of the current row's date cell (<c>t="d"</c>) at <paramref name="ordinal"/>, or null when the
            /// cell is not a date cell or shows a formula instead of a stored value.
            /// </summary>
            internal string? GetStoredDateText(int ordinal) {
                int cellIndex = _currentRowOffset + ordinal;
                if ((Utf8CellKind)(_cellKinds![cellIndex] & CellKindMask) != Utf8CellKind.Date) return null;
                if (_formulaLengths != null && _formulaLengths[cellIndex] >= 0 && !_options.UseCachedFormulaResult) return null;
                int length = _valueLengths![cellIndex];
                return length < 0 ? null : DecodeString(_valueStarts![cellIndex], length);
            }

            internal bool IsCellPresent(int ordinal) {
                EnsureNotDisposed();
                return (Utf8CellKind)(_cellKinds![_currentRowOffset + ordinal] & CellKindMask) != Utf8CellKind.Missing;
            }

            /// <summary>Reads one cell of the current row as an object. Returns false for a missing cell or one without a value.</summary>
            internal bool TryReadCellValue(int ordinal, out object? value) {
                int cellIndex = _currentRowOffset + ordinal;
                byte kind = _cellKinds![cellIndex];
                // The indexer stores shared text as an index into the table when no formula can replace it.
                if (kind == (byte)Utf8CellKind.SharedString && _formulaLengths == null
                    && _valueLengths![cellIndex] == SharedStringIndexValueLength) {
                    value = _owner.GetSharedString(_valueStarts![cellIndex]);
                } else if ((kind & CellKindMask) == (byte)Utf8CellKind.Missing) {
                    value = null;
                } else {
                    ReadValue(ordinal, XmlDataReaderTargetKind.None, out _, out _, out _, out _, out _, out _, out value);
                }
                return value != null;
            }

            internal void ReadValue(
                int ordinal,
                XmlDataReaderTargetKind targetKind,
                out XmlDataReaderPrimitiveKind primitiveKind,
                out double doubleValue,
                out DateTime dateTimeValue,
                out bool booleanValue,
                out bool isFormulaText,
                out bool deferObjectMaterialization,
                out object? objectValue) {
                EnsureNotDisposed();
                primitiveKind = XmlDataReaderPrimitiveKind.None;
                doubleValue = 0;
                dateTimeValue = default;
                booleanValue = false;
                isFormulaText = false;
                deferObjectMaterialization = false;
                objectValue = null;

                int cellIndex = _currentRowOffset + ordinal;
                byte encodedCellKind = _cellKinds![cellIndex];
                Utf8CellKind cellKind = (Utf8CellKind)(encodedCellKind & CellKindMask);
                if (cellKind == Utf8CellKind.Missing) {
                    return;
                }

                bool useFormula = _formulaLengths != null
                    && _formulaLengths[cellIndex] >= 0
                    && (!_options.UseCachedFormulaResult
                        || (_valueLengths![cellIndex] < 0
                            && _valueLengths[cellIndex] != SharedStringIndexValueLength));
                int start = useFormula ? _formulaStarts![cellIndex] : _valueStarts![cellIndex];
                int length = useFormula ? _formulaLengths![cellIndex] : _valueLengths![cellIndex];
                if (!useFormula
                    && cellKind == Utf8CellKind.SharedString
                    && length == SharedStringIndexValueLength) {
                    objectValue = _owner.GetSharedString(start);
                    return;
                }
                if (length < 0) {
                    return;
                }

                if (useFormula) {
                    isFormulaText = true;
                    objectValue = DecodeString(start, length);
                    return;
                }

                ReadOnlySpan<byte> value = _buffer!.AsSpan(start, length);
                if ((encodedCellKind & DisplayFormatCellKindFlag) != 0
                    ? TryReadDisplayText(cellKind, start, length, value, out string displayed)
                    : (cellKind == Utf8CellKind.Number || cellKind == Utf8CellKind.Date) && _options.DisplayText != null
                        && TryReadInheritedDisplayText(ordinal, cellKind, start, length, value, out displayed)) {
                    objectValue = displayed;
                    return;
                }
                switch (cellKind) {
                    case Utf8CellKind.SharedString:
                        if (TryParseInt32(value, out int sharedStringIndex)) {
                            objectValue = _owner.GetSharedString(sharedStringIndex);
                        } else {
                            string sharedStringText = DecodeString(start, length);
                            objectValue = TryParseSharedStringIndex(sharedStringText, out sharedStringIndex)
                                ? _owner.GetSharedString(sharedStringIndex)
                                : sharedStringText;
                        }

                        return;
                    case Utf8CellKind.Boolean:
                        bool parsedBoolean = value.IndexOf((byte)'&') >= 0
                            ? ExcelBooleanCellText.IsTrue(DecodeString(start, length))
                            : ExcelBooleanCellText.IsTrue(value);
                        if (targetKind == XmlDataReaderTargetKind.String) {
                            objectValue = parsedBoolean.ToString();
                        } else if (targetKind == XmlDataReaderTargetKind.Boolean) {
                            primitiveKind = XmlDataReaderPrimitiveKind.Boolean;
                            booleanValue = parsedBoolean;
                        } else {
                            objectValue = BoxBoolean(parsedBoolean);
                        }
                        return;
                    case Utf8CellKind.Date:
                        string dateText = DecodeString(start, length);
                        objectValue = targetKind == XmlDataReaderTargetKind.String
                            ? dateText
                            : ExcelIsoDateText.TryParse(dateText, _options.Culture, out DateTime parsedDate)
                            ? _boxes.Box(parsedDate)
                            : dateText;
                        return;
                    case Utf8CellKind.String:
                    case Utf8CellKind.InlineString:
                        objectValue = Utilities.ExcelSanitizer.DecodeXString(DecodeString(start, length));
                        return;
                    case Utf8CellKind.Error:
                        objectValue = DecodeString(start, length);
                        return;
                    case Utf8CellKind.Number:
                        bool dateStyle = (encodedCellKind & DateStyleCellKindFlag) != 0;
                        deferObjectMaterialization =
                            targetKind == XmlDataReaderTargetKind.Numeric
                            && dateStyle;
                        ReadNumberValue(cellIndex, value, dateStyle, (encodedCellKind & CalendarStyleCellKindFlag) != 0, targetKind, out primitiveKind, out doubleValue, out dateTimeValue, out objectValue);
                        return;
                    default:
                        return;
                }
            }

            public void Dispose() {
                if (_disposed) {
                    return;
                }

                StopRowBatches();
                StopStreaming();
                DisposePartWindow();
                _disposed = true;
                _boxes.Release();
                ReleaseSharedMappingStorage();
                if (_buffer != null) {
                    if (_ownsBuffer) {
                        if (_mappingBufferFromSharedPool) ArrayPool<byte>.Shared.Return(_buffer, clearArray: true);
                        else OpenXmlPartBufferPool.Return(_buffer);
                    }
                    _buffer = null;
                }

                ReturnRowArray(ref _rowIndexes);
                ReturnRowArray(ref _rowContentStarts);
                ReturnRowArray(ref _rowContentEnds);
                ReturnRowArray(ref _valueStarts);
                ReturnRowArray(ref _valueLengths);
                ReturnRowArray(ref _formulaStarts);
                ReturnRowArray(ref _formulaLengths);
                ReturnImplicitCellTagCache();
#if NET8_0_OR_GREATER
                ReturnExplicitCellTagCache();
#endif
                ReturnDecodedValues();
                ReturnStoredTextCache();
                if (_stringCache != null) {
                    ArrayPool<Utf8StringCacheEntry>.Shared.Return(_stringCache, clearArray: true);
                    _stringCache = null;
                }
                if (_cellKinds != null) {
                    ExcelArrayPool.Return(_cellKinds);
                    _cellKinds = null;
                }
            }

            private static bool TryReadWorksheetBuffer(Stream stream, CancellationToken ct, out byte[]? buffer, out int length) {
                buffer = null;
                length = 0;
                if (!TryReadUtf8WorksheetPrefix(stream, ct, out byte[] prefix, out int prefixLength)) return false;
                try {
                    buffer = OpenXmlPartBufferPool.Rent(InitialBufferSize);
                    Buffer.BlockCopy(prefix, 0, buffer, 0, prefixLength);
                    length = prefixLength;
                } finally {
                    ArrayPool<byte>.Shared.Return(prefix, clearArray: true);
                }
                while (true) {
                    if (ct.CanBeCanceled) {
                        ct.ThrowIfCancellationRequested();
                    }

                    if (length == buffer.Length) {
                        if (buffer.Length >= MaximumBufferSize) {
                            if (stream.ReadByte() >= 0) {
                                OpenXmlPartBufferPool.Return(buffer, retain: false);
                                buffer = null;
                                length = 0;
                                return false;
                            }

                            return true;
                        }

                        int nextSize = Math.Min(MaximumBufferSize, checked(buffer.Length * 2));
                        byte[] next = OpenXmlPartBufferPool.Rent(nextSize);
                        Buffer.BlockCopy(buffer, 0, next, 0, length);
                        OpenXmlPartBufferPool.Return(buffer, retain: false);
                        buffer = next;
                    }

                    int read = stream.Read(buffer, length, buffer.Length - length);
                    if (read == 0) {
                        return true;
                    }

                    length += read;
                }
            }

            private bool TryIndexRows(int firstRow, int lastRow, CancellationToken ct) {
                try {
                    return TryIndexRowsCore(firstRow, lastRow, ct);
                } finally {
                    // Helpers read the shared buffer; join them before any caller can release it.
                    StopParallelIndex();
                }
            }

            private bool TryIndexRowsCore(int firstRow, int lastRow, CancellationToken ct) {
                // The loop lives in the overload, so the JIT can start it at the quick tier.
                Span<int> namespacePrefixStarts = stackalloc int[MaximumFastXmlAttributes];
                Span<int> namespacePrefixLengths = stackalloc int[MaximumFastXmlAttributes];
                Span<int> namespaceUriStarts = stackalloc int[MaximumFastXmlAttributes];
                Span<int> namespaceUriLengths = stackalloc int[MaximumFastXmlAttributes];
                return TryIndexRowsCore(firstRow, lastRow, ct,
                    namespacePrefixStarts, namespacePrefixLengths, namespaceUriStarts, namespaceUriLengths);
            }

            private bool TryIndexRowsCore(int firstRow, int lastRow, CancellationToken ct,
                Span<int> namespacePrefixStarts, Span<int> namespacePrefixLengths,
                Span<int> namespaceUriStarts, Span<int> namespaceUriLengths) {
                ct.ThrowIfCancellationRequested();
                if (!HasSupportedUtf8Encoding()) {
                    return false;
                }

                int namespacePrefixCount = 0;
                bool hasCanonicalRootNamespaces = false;
                int position = 0;
                Utf8Tag sheetData = default;
                bool foundSheetData = false;
                bool foundRoot = false;
                while (TryReadNextTag(ref position, _length, out Utf8Tag tag)) {
                    ct.ThrowIfCancellationRequested();
                    if (!tag.IsEnd
                        && LocalNameEquals(tag, "worksheet")) {
                        if (foundRoot) return false;
                        foundRoot = true;
                        SetWorksheetPrefix(tag);
                        hasCanonicalRootNamespaces = ValidateCanonicalNamespaceUsage(
                            tag,
                            isRootStartTag: true,
                            namespacePrefixStarts,
                            namespacePrefixLengths,
                            namespaceUriStarts,
                            namespaceUriLengths,
                            ref namespacePrefixCount);
                    }
                    if (!tag.IsEnd && IsIndexedTag(tag) && LocalNameEquals(tag, "sheetData")) {
                        sheetData = tag;
                        foundSheetData = true;
                        break;
                    }
                }

                if (!foundSheetData || _parseFailed) {
                    return false;
                }

                if (sheetData.IsEmpty) {
                    return true;
                }
                _sheetDataContentStart = sheetData.End + 1;

                int nextImplicitRow = 1;
                int previousRow = 0;
                bool repeatedRowShapeValidated = false;
                while (position < _length || TryAdvanceInflation(ref position, ct)) {
                    ct.ThrowIfCancellationRequested();
                    SkipWhitespaceBetweenRows(ref position);
                    if (_parallelIndex != null && position >= _parallelIndex.NextBoundary
                        && TryStitchParallelChunk(ref position, ref previousRow, ct)) {
                        nextImplicitRow = previousRow + 1;
                        continue;
                    }
                    int tagSearchStart = position;
                    Utf8Tag tag = default;
                    int rowIndex = 0;
                    bool rowAlreadyIndexed = false;
                    // Exact attribute-free row tags already prove their XML syntax.
                    // This does not prove the row number: a later explicit cell can
                    // still require the ordinary coordinate lookahead below.
                    bool simpleImplicitRow = IsAttributeFreeRowTag(position);
                    bool repeatedRow = !simpleImplicitRow && repeatedRowShapeValidated
                        && TryReadRepeatedRowStartTag(
                            ref position,
                            out tag,
                            out rowIndex);
                    if (simpleImplicitRow) {
                        int prefix = _worksheetPrefixLength;
                        tag = new Utf8Tag(position, position + 4 + prefix, position + 1, position + 4 + prefix,
                            position + 1 + prefix, isEnd: false, isEmpty: false);
                        position += 5 + prefix;
                    } else if (!repeatedRow
                        && !TryReadNextTag(ref position, _length, out tag)) {
                        return false;
                    }
                    if (!simpleImplicitRow && !repeatedRow && ContainsNonWhitespace(tagSearchStart, tag.Start)) {
                        _sheetDataSupportsFastValidation = false;
                    }
                    if (tag.IsEnd && IsIndexedTag(tag) && LocalNameEquals(tag, "sheetData")) {
                        _sheetDataEndTagStart = tag.Start;
                        return !_parseFailed;
                    }

                    if (tag.IsEnd || !IsIndexedTag(tag) || !LocalNameEquals(tag, "row")) {
                        return false;
                    }

                    int indexedRowContentStart = position;
                    if (!repeatedRow) {
                        bool rowSupportsFastValidation = simpleImplicitRow || ValidateCanonicalTagAttributes(
                            tag,
                            out bool rowDeclaresDefaultNamespace,
                            out _,
                            out bool rowHasPrefixedAttributes)
                            && !rowDeclaresDefaultNamespace
                            && (!rowHasPrefixedAttributes
                                || hasCanonicalRootNamespaces
                                && ValidateCanonicalNamespaceUsage(
                                    tag,
                                    isRootStartTag: false,
                                    namespacePrefixStarts,
                                    namespacePrefixLengths,
                                    namespaceUriStarts,
                                    namespaceUriLengths,
                                    ref namespacePrefixCount));
                        if (!rowSupportsFastValidation) {
                            _sheetDataSupportsFastValidation = false;
                        }

                        bool hasRowReference = false;
                        int rowReferenceStart = 0;
                        int rowReferenceLength = 0;
                        if (!simpleImplicitRow
                            && !TryGetAttribute(tag, "r", out hasRowReference, out rowReferenceStart, out rowReferenceLength)) {
                            return false;
                        }

                        rowIndex = hasRowReference
                            ? ParsePositiveInt(_buffer!, rowReferenceStart, rowReferenceLength)
                            : nextImplicitRow;
                        if (!hasRowReference && !tag.IsEmpty) {
                            if (rowSupportsFastValidation && rowIndex >= firstRow && rowIndex <= lastRow) {
                                EnsureRowCapacity(_rowCount + 1);
                                int provisionalRowOffset = GetQualificationRowOffset(_rowCount);
                                rowAlreadyIndexed = TryIndexCanonicalImplicitDenseRow(
                                    ref position, rowIndex, provisionalRowOffset, ct);
                            }
                            if (!rowAlreadyIndexed
                                && !TryInferImplicitRowIndex(position, nextImplicitRow, ct, out rowIndex)) {
                                return false;
                            }
                        }
                        if (rowSupportsFastValidation) {
                            repeatedRowShapeValidated = !simpleImplicitRow && TryCaptureRepeatedRowShape(tag, rowIndex);
                        }
                    }
                    if (rowIndex <= 0 || rowIndex <= previousRow) {
                        return false;
                    }

                    previousRow = rowIndex;
                    nextImplicitRow = rowIndex + 1;
                    bool includeRow = rowIndex >= firstRow && rowIndex <= lastRow;
                    int rowOffset = -1;
                    if (includeRow) {
                        EnsureRowCapacity(_rowCount + 1);
                        rowOffset = GetQualificationRowOffset(_rowCount);
                        if (!rowAlreadyIndexed) InitializeMetadataRow(rowOffset);
                    }

                    if (!tag.IsEmpty && !rowAlreadyIndexed) {
                        int rowContentStart = position;
                        bool indexedCanonicalRow = rowOffset >= 0
                            && TryIndexNumberedDenseRow(ref position, rowIndex, rowOffset, ct);
                        if (!indexedCanonicalRow) {
                            position = rowContentStart;
                            if (rowOffset >= 0) {
                                InitializeMetadataRow(rowOffset);
                            }
                            if (!TryIndexRow(ref position, rowIndex, rowOffset, includeRow, ct)) {
                                return false;
                            }
                        }
                    }

                    if (includeRow) {
                        _rowIndexes![_rowCount] = rowIndex;
                        RetainQualifiedRowPosition(_rowCount, indexedRowContentStart, position);
                        if (_batchSink != null) AddRowToBatch(rowIndex, tag.Start, indexedRowContentStart, position, rowOffset);
                        _rowCount++;
                        // Handed-over rows need no retained positions, so the background pass reuses its row slots.
                        if (_batchSink != null && _rowCount == RowBatchRows) _rowCount = 8;
                        if (_streaming) PublishStreamRows();
                    }

                    // A few sequential rows first resolve the style and shared-string parts helpers read.
                    if ((repeatedRowShapeValidated || simpleImplicitRow && rowAlreadyIndexed)
                        && !_parallelIndexAttempted && _rowCount >= 8) {
                        TryStartParallelIndex(firstRow, lastRow, position);
                    }
                }

                return false;
            }

            private bool TryIndexRow(
                ref int position,
                int rowIndex,
                int rowOffset,
                bool rowWithinRange,
                CancellationToken ct) {
                int nextColumn = 1;
                int previousColumn = 0;
                while (position < _length) {
                    ct.ThrowIfCancellationRequested();
                    int originalPosition = position;
                    int originalNextColumn = nextColumn;
                    bool compactTag = TryReadCompactCellStartTag(
                        ref position,
                        ref nextColumn,
                        out Utf8Tag tag,
                        out int columnIndex,
                        out Utf8CellKind kind,
                        out int styleIndex);
                    if (!compactTag) {
                        position = originalPosition;
                        nextColumn = originalNextColumn;
                        if (!TryReadNextTag(ref position, _length, out tag)) {
                            return false;
                        }
                        if (tag.IsEnd && IsIndexedTag(tag) && LocalNameEquals(tag, "row")) {
                            if (ContainsNonWhitespace(originalPosition, tag.Start)) {
                                _sheetDataSupportsFastValidation = false;
                            }
                            UpdateUsedBounds(rowIndex, previousColumn);
                            return true;
                        }
                        _sheetDataSupportsFastValidation = false;
                        if (tag.IsEnd
                            || !IsIndexedTag(tag)
                            || !LocalNameEquals(tag, "c")
                            || !TryGetCellAttributes(tag, ref nextColumn, out columnIndex, out kind, out styleIndex)) {
                            return false;
                        }
                    }
                    if (columnIndex <= previousColumn) {
                        return false;
                    }

                    int firstColumnInRow = previousColumn == 0 ? columnIndex : 0;
                    previousColumn = columnIndex;
                    if (firstColumnInRow > 0
                        && (_minimumCellColumn == int.MaxValue || firstColumnInRow < _minimumCellColumn)) {
                        _minimumCellColumn = firstColumnInRow;
                    }
                    int ordinal = columnIndex - _firstColumn;
                    if (!rowWithinRange || (uint)ordinal >= (uint)_fieldCount) {
                        _cellsFitWithinRange = false;
                    }

                    int cellIndex = rowOffset >= 0 && (uint)ordinal < (uint)_fieldCount
                        ? rowOffset + ordinal
                        : -1;
                    if (cellIndex >= 0 && UsesSparseRows) ResetSparseCell(cellIndex);

                    bool sharedFormulaFollower = false;
                    bool hasCachedValue = false;
                    int valueStart = -1;
                    int valueLength = -1;
                    if (!tag.IsEmpty) {
                        int contentPosition = position;
                        if (!TryIndexCompactValueCell(
                                ref position,
                                cellIndex,
                                kind,
                                out hasCachedValue,
                                out valueStart,
                                out valueLength)
                            && !TryIndexCompactFormulaCell(
                                ref position,
                                cellIndex,
                                kind,
                                out hasCachedValue,
                                out valueStart,
                                out valueLength)) {
                            _sheetDataSupportsFastValidation = false;
                            position = contentPosition;
                            if (!TryIndexCell(
                                    ref position,
                                    cellIndex,
                                    kind,
                                    out sharedFormulaFollower,
                                    out hasCachedValue,
                                    out valueStart,
                                    out valueLength)) {
                                return false;
                            }
                        }
                    }

                    int sharedStringIndex = ValidateIndexedCell(
                        rowIndex,
                        columnIndex,
                        kind,
                        styleIndex,
                        sharedFormulaFollower,
                        hasCachedValue,
                        valueStart,
                        valueLength);
                    if (cellIndex >= 0) {
                        if (sharedStringIndex >= 0) {
                            _valueStarts![cellIndex] = sharedStringIndex;
                            _valueLengths![cellIndex] = SharedStringIndexValueLength;
                        }
                        _cellKinds![cellIndex] = EncodeCellKind(kind, styleIndex);
                    }
                }

                return false;
            }

            private void UpdateUsedBounds(int rowIndex, int lastColumnInRow) {
                if (lastColumnInRow <= 0) {
                    return;
                }

                if (_minimumCellRow == int.MaxValue) {
                    _minimumCellRow = rowIndex;
                }
                _maximumCellRow = rowIndex;
                if (lastColumnInRow > _maximumCellColumn) {
                    _maximumCellColumn = lastColumnInRow;
                }
            }

            private bool TryIndexSimpleInlineStringCell(ref int position, Utf8Tag inlineStringTag, int cellIndex) {
                if (inlineStringTag.IsEmpty) {
                    if (cellIndex >= 0) {
                        _valueStarts![cellIndex] = inlineStringTag.End;
                        _valueLengths![cellIndex] = 0;
                    }

                    return TryReadInlineStringCellEnd(ref position, inlineStringTag.End + 1);
                }

                int contentBoundary = inlineStringTag.End + 1;
                if (!TryReadNextTag(ref position, _length, out Utf8Tag textTag)
                    || ContainsNonWhitespace(contentBoundary, textTag.Start)
                    || textTag.IsEnd
                    || !IsIndexedTag(textTag)
                    || !LocalNameEquals(textTag, "t")) {
                    return false;
                }

                int valueStart = textTag.End;
                int valueLength = 0;
                int nextBoundary = textTag.End + 1;
                if (!textTag.IsEmpty) {
                    if (!TryReadNextTag(ref position, _length, out Utf8Tag textEndTag)
                        || !textEndTag.IsEnd
                        || !IsIndexedTag(textEndTag)
                        || !LocalNamesEqual(textTag, textEndTag)
                        || ContainsByte(textTag.End + 1, textEndTag.Start, (byte)'<')) {
                        return false;
                    }

                    valueStart = textTag.End + 1;
                    valueLength = Math.Max(0, textEndTag.Start - valueStart);
                    nextBoundary = textEndTag.End + 1;
                }

                if (!TryReadNextTag(ref position, _length, out Utf8Tag inlineStringEndTag)
                    || ContainsNonWhitespace(nextBoundary, inlineStringEndTag.Start)
                    || !inlineStringEndTag.IsEnd
                    || !IsIndexedTag(inlineStringEndTag)
                    || !LocalNamesEqual(inlineStringTag, inlineStringEndTag)) {
                    return false;
                }

                if (cellIndex >= 0) {
                    _valueStarts![cellIndex] = valueStart;
                    _valueLengths![cellIndex] = valueLength;
                }

                return TryReadInlineStringCellEnd(ref position, inlineStringEndTag.End + 1);
            }

            private bool TryReadInlineStringCellEnd(ref int position, int contentBoundary) {
                return TryReadNextTag(ref position, _length, out Utf8Tag cellEndTag)
                    && !ContainsNonWhitespace(contentBoundary, cellEndTag.Start)
                    && cellEndTag.IsEnd
                    && IsIndexedTag(cellEndTag)
                    && LocalNameEquals(cellEndTag, "c");
            }

            private void ReadNumberValue(
                int ordinal,
                ReadOnlySpan<byte> value,
                bool dateStyle,
                bool calendarStyle,
                XmlDataReaderTargetKind targetKind,
                out XmlDataReaderPrimitiveKind primitiveKind,
                out double doubleValue,
                out DateTime dateTimeValue,
                out object? objectValue) {
                primitiveKind = XmlDataReaderPrimitiveKind.None;
                doubleValue = 0;
                dateTimeValue = default;
                objectValue = null;
                ReadOnlySpan<byte> trimmed = TrimAsciiWhitespace(value);
                if (targetKind == XmlDataReaderTargetKind.String) {
                    if (dateStyle && TryParseDouble(trimmed, out double serialDate)
                        && _owner.TryFromExcelSerialDate(serialDate, calendarStyle, out DateTime serialDateValue)) {
                        objectValue = serialDateValue.ToString(_options.Culture);
                    } else {
                        objectValue = DecodeString(_valueStarts![ordinal], _valueLengths![ordinal]);
                    }

                    return;
                }

                if (TryParseDouble(trimmed, out double number)) {
                    if (dateStyle && targetKind != XmlDataReaderTargetKind.Numeric) {
                        if (_owner.TryFromExcelSerialDate(number, calendarStyle, out DateTime date)) {
                            if (targetKind == XmlDataReaderTargetKind.DateTime) {
                                primitiveKind = XmlDataReaderPrimitiveKind.DateTime;
                                dateTimeValue = date;
                            } else {
                                objectValue = _boxes.Box(date);
                            }
                        } else {
                            // A serial without a DateTime (Excel shows ####) reads as a double in every reader,
                            // whatever NumericAsDecimal says.
                            objectValue = number;
                        }

                        return;
                    }

                    if (targetKind == XmlDataReaderTargetKind.Numeric) {
                        primitiveKind = XmlDataReaderPrimitiveKind.Double;
                        doubleValue = number;
                        return;
                    }

                    if (!_options.NumericAsDecimal) {
                        objectValue = _boxes.Box(number);
                        return;
                    }

                    if (TryConvertExcelNumberToDecimal(number, out decimal decimalNumber)) {
                        objectValue = decimalNumber;
                        return;
                    }

                    objectValue = number;
                    return;
                }

                ReadDecodedNumberValue(
                    dateStyle,
                    calendarStyle,
                    DecodeString(_valueStarts![ordinal], _valueLengths![ordinal]),
                    targetKind,
                    out primitiveKind,
                    out doubleValue,
                    out dateTimeValue,
                    out objectValue);
            }

            private void ReadDecodedNumberValue(
                bool dateStyle,
                bool calendarStyle,
                string value,
                XmlDataReaderTargetKind targetKind,
                out XmlDataReaderPrimitiveKind primitiveKind,
                out double doubleValue,
                out DateTime dateTimeValue,
                out object? objectValue) {
                primitiveKind = XmlDataReaderPrimitiveKind.None;
                doubleValue = 0;
                dateTimeValue = default;
                objectValue = null;

                bool parsedNumber = TryParseExcelNumberAsDouble(value, _options.Culture, out double number);
                if (parsedNumber
                    && dateStyle
                    && targetKind != XmlDataReaderTargetKind.Numeric) {
                    if (_owner.TryFromExcelSerialDate(number, calendarStyle, out DateTime date)) {
                        if (targetKind == XmlDataReaderTargetKind.DateTime) {
                            primitiveKind = XmlDataReaderPrimitiveKind.DateTime;
                            dateTimeValue = date;
                        } else {
                            objectValue = date;
                        }
                    } else {
                        // Dateless serials read as a double, as in the other readers.
                        objectValue = number;
                    }

                    return;
                }

                if (parsedNumber
                    && targetKind == XmlDataReaderTargetKind.Numeric) {
                    primitiveKind = XmlDataReaderPrimitiveKind.Double;
                    doubleValue = number;
                    return;
                }

                if (!_options.NumericAsDecimal && parsedNumber) {
                    objectValue = number;
                    return;
                }

                if (_options.NumericAsDecimal && parsedNumber) {
                    objectValue = TryConvertExcelNumberToDecimal(number, out decimal decimalNumber)
                        ? decimalNumber
                        : number;
                    return;
                }

                objectValue = value;
            }

            /// <summary>
            /// Formats a cell flagged as carrying a display number format. The flag is set from the style index while
            /// the row is indexed; the index itself is read back from the cell's start tag, which precedes the value.
            /// </summary>
            private bool TryReadDisplayText(Utf8CellKind cellKind, int start, int length, ReadOnlySpan<byte> value, out string text) {
                text = string.Empty;
                ExcelCellDisplayText? display = _options.DisplayText;
                if (display == null || !TryFindElementStart(start, CellElementName, out int tagEnd)
                    || !TryReadUIntAttribute(_buffer!, tagEnd, start, StyleAttributeName, out bool present, out uint styleIndex)
                    || !present) {
                    return false;
                }
                return TryFormatDisplayValue(display, cellKind, start, length, value, styleIndex, out text);
            }

            /// <summary>
            /// Formats an unflagged numeric or date cell that has no <c>s</c> attribute of its own through the custom style
            /// of its row or the style of its column.
            /// </summary>
            private bool TryReadInheritedDisplayText(int ordinal, Utf8CellKind cellKind, int start, int length, ReadOnlySpan<byte> value, out string text) {
                text = string.Empty;
                ExcelCellDisplayText? display = _options.DisplayText;
                if (display == null || !InheritedDisplayStylesPossible()) return false;
                byte[] buffer = _buffer!;
                if (!TryFindElementStart(start, CellElementName, out int cellTagEnd)
                    || !TryReadUIntAttribute(buffer, cellTagEnd, start, StyleAttributeName, out bool explicitStyle, out _)
                    || explicitStyle) {
                    return false;
                }
                uint? rowStyle = GetSelectedRowDisplayStyle(cellTagEnd);
                uint? inherited = _owner.ResolveInheritedDisplayStyle(rowStyle, _firstColumn + ordinal);
                return inherited.HasValue && TryFormatDisplayValue(display, cellKind, start, length, value, inherited.Value, out text);
            }

            private bool TryFormatDisplayValue(ExcelCellDisplayText display, Utf8CellKind cellKind, int start, int length,
                ReadOnlySpan<byte> value, uint styleIndex, out string text) {
                text = string.Empty;
                if (cellKind == Utf8CellKind.Date) {
                    return display.TryFormatIsoDate(DecodeString(start, length), styleIndex, out text);
                }
                // Entity-encoded number text is decoded before parsing, as the typed value path does.
                double number;
                if (value.IndexOf((byte)'&') >= 0) {
                    if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(DecodeString(start, length).Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out number)) return false;
                } else if (!TryParseDouble(TrimAsciiWhitespace(value), out number)) {
                    return false;
                }
                text = display.FormatNumber(number, styleIndex);
                return true;
            }

            private static readonly byte[] CellElementName = { (byte)'c' };
            private static readonly byte[] RowElementName = { (byte)'r', (byte)'o', (byte)'w' };
            private static readonly byte[] StyleAttributeName = { (byte)'s' };
            private static readonly byte[] CustomFormatAttributeName = Encoding.ASCII.GetBytes("customFormat");
            private int _displayRowStylePhysicalRow = -1;
            private uint? _displayRowStyle;
            private int _inheritedDisplayStylesPossible = -1;

            /// <summary>
            /// Row inheritance needs a row with <c>customFormat</c>; when the whole worksheet is indexed and holds none,
            /// only column styles can apply.
            /// </summary>
            private bool InheritedDisplayStylesPossible() {
                if (_inheritedDisplayStylesPossible < 0) {
                    bool rowStyles = _streaming || _windowedPart || _buffer!.AsSpan(0, _length).IndexOf(CustomFormatAttributeName) >= 0;
                    _inheritedDisplayStylesPossible = rowStyles || _owner.HasFormattedColumnStyles ? 1 : 0;
                }
                return _inheritedDisplayStylesPossible == 1;
            }

            /// <summary>Reads the custom style of the selected row once, from the row start tag before its first cell.</summary>
            private uint? GetSelectedRowDisplayStyle(int cellTagEnd) {
                if (_displayRowStylePhysicalRow == _selectedPhysicalRow) return _displayRowStyle;
                _displayRowStylePhysicalRow = _selectedPhysicalRow;
                _displayRowStyle = null;
                byte[] buffer = _buffer!;
                if (TryFindElementStart(cellTagEnd, RowElementName, out int rowTagEnd, MaximumRowPrefixBytes)
                    && TryReadAttributeValue(buffer, rowTagEnd, buffer.Length, CustomFormatAttributeName, out int formatStart, out int formatEnd)
                    && (formatEnd - formatStart == 1 && buffer[formatStart] == (byte)'1'
                        || formatEnd - formatStart == 4 && buffer[formatStart] == (byte)'t')
                    && TryReadUIntAttribute(buffer, rowTagEnd, buffer.Length, StyleAttributeName, out bool present, out uint rowStyle)
                    && present) {
                    _displayRowStyle = rowStyle;
                }
                return _displayRowStyle;
            }

            /// <summary>
            /// Finds the nearest start tag with the given local name before <paramref name="before"/> and returns the
            /// position just after its name, where its attributes begin.
            /// </summary>
            private bool TryFindElementStart(int before, byte[] localName, out int nameEnd, int maximumDistance = MaximumCellPrefixBytes) {
                nameEnd = -1;
                byte[] buffer = _buffer!;
                int limit = Math.Max(0, before - maximumDistance);
                for (int position = before - 1; position >= limit; position--) {
                    if (buffer[position] != (byte)'<') continue;
                    int nameStart = position + 1;
                    if (nameStart >= before || buffer[nameStart] == (byte)'/') continue;
                    int end = nameStart;
                    while (end < before && !IsXmlNameDelimiter(buffer[end])) end++;
                    int localStart = nameStart;
                    for (int i = nameStart; i < end; i++) {
                        if (buffer[i] == (byte)':') localStart = i + 1;
                    }
                    if (buffer.AsSpan(localStart, end - localStart).SequenceEqual(localName)) {
                        nameEnd = end;
                        return true;
                    }
                }
                return false;
            }

            private const int MaximumCellPrefixBytes = 64 * 1024;
            private const int MaximumRowPrefixBytes = 16 * 1024 * 1024;

            private static bool IsXmlWhitespace(byte value) =>
                value == 0x20 || value == 0x09 || value == 0x0D || value == 0x0A;

            private static bool IsXmlNameDelimiter(byte value) =>
                IsXmlWhitespace(value) || value == (byte)'>' || value == (byte)'/';

            /// <summary>Reads an unsigned attribute; false only when the tag cannot be parsed or the value is not a number.</summary>
            private static bool TryReadUIntAttribute(byte[] buffer, int position, int end, byte[] name, out bool present, out uint value) {
                value = 0;
                present = TryReadAttributeValue(buffer, position, end, name, out int valueStart, out int valueEnd);
                if (!present) return true;
                if (valueStart == valueEnd) return false;
                uint parsed = 0;
                for (int i = valueStart; i < valueEnd; i++) {
                    uint digit = (uint)(buffer[i] - (byte)'0');
                    if (digit > 9U || parsed > (uint.MaxValue - digit) / 10U) return false;
                    parsed = parsed * 10U + digit;
                }
                value = parsed;
                return true;
            }

            /// <summary>Finds an unprefixed attribute in the start tag whose attributes begin at <paramref name="position"/>.</summary>
            private static bool TryReadAttributeValue(byte[] buffer, int position, int end, byte[] name, out int valueStart, out int valueEnd) {
                valueStart = valueEnd = -1;
                while (position < end && buffer[position] != (byte)'>') {
                    while (position < end && IsXmlWhitespace(buffer[position])) position++;
                    if (position < end && buffer[position] == (byte)'/') { position++; continue; }
                    int nameStart = position;
                    while (position < end && buffer[position] != (byte)'=' && buffer[position] != (byte)'>'
                        && !IsXmlWhitespace(buffer[position])) position++;
                    int nameEnd = position;
                    while (position < end && buffer[position] != (byte)'"' && buffer[position] != 0x27 && buffer[position] != (byte)'>') position++;
                    if (position >= end || buffer[position] == (byte)'>') return false;
                    byte quote = buffer[position++];
                    int start = position;
                    while (position < end && buffer[position] != quote) position++;
                    if (position >= end) return false;
                    if (buffer.AsSpan(nameStart, nameEnd - nameStart).SequenceEqual(name)) {
                        valueStart = start;
                        valueEnd = position;
                        return true;
                    }
                    position++;
                }
                return false;
            }

            private bool IsDateStyle(int styleIndex) {
                if (styleIndex < 0 || !TreatDatesForIndex) {
                    return false;
                }

                return _owner.Styles.IsDateLike((uint)styleIndex);
            }

            private string DecodeString(int start, int length) {
                if (length <= 0) {
                    return string.Empty;
                }

                if (length <= MaximumCachedStringBytes) {
                    if (_stringCacheBypassRemaining > 0) {
                        _stringCacheBypassRemaining--;
                        return DecodeXmlText(start, length);
                    }
                    // Mostly unique text fills the table and then only pays for probes.
                    // Sample the hit rate and pause lookups while repeats stay rare.
                    if (++_stringCacheLookups == StringCacheSampleSize) {
                        if (_stringCacheHits < StringCacheSampleSize / 16) {
                            _stringCacheBypassRemaining = StringCacheSampleSize * 8;
                        }
                        _stringCacheLookups = 0;
                        _stringCacheHits = 0;
                    }
                    Utf8StringCacheEntry[] stringCache = _stringCache ??= RentStringCache();
                    int hash = ComputeHash(_buffer!, start, length);
                    int slot = hash & (StringCacheSize - 1);
                    for (int probe = 0; probe < 8; probe++) {
                        ref Utf8StringCacheEntry entry = ref stringCache[(slot + probe) & (StringCacheSize - 1)];
                        if (entry.Value == null) {
                            string decoded = DecodeXmlText(start, length);
                            entry = new Utf8StringCacheEntry(hash, start, length, decoded);
                            return decoded;
                        }

                        if (entry.Hash == hash
                            && entry.Length == length
                            && _buffer!.AsSpan(entry.Start, entry.Length).SequenceEqual(_buffer.AsSpan(start, length))) {
                            _stringCacheHits++;
                            return entry.Value;
                        }
                    }
                }

                return DecodeXmlText(start, length);
            }

            // Every read decodes its header row, so the table comes from the pool rather than the heap.
            private static Utf8StringCacheEntry[] RentStringCache() {
                Utf8StringCacheEntry[] cache = ArrayPool<Utf8StringCacheEntry>.Shared.Rent(StringCacheSize);
                Array.Clear(cache, 0, cache.Length);
                return cache;
            }

            [MethodImpl(MethodImplOptions.NoInlining)]
            private string DecodeXmlText(int start, int length) {
#if NET8_0_OR_GREATER
                // A qualified ASCII prefix proves the byte count is the character
                // count and that neither entity nor CR normalization is needed.
                if (!_canonicalTextHasNonSimpleBytes && length <= _validatedCanonicalTextLength - start)
                    return Encoding.ASCII.GetString(_buffer!, start, length);
                if (TryDecodePredefinedXmlEntities(start, length, out string decoded)) return decoded;
#endif
                // XML normalizes literal line endings before expanding character references.
                // A referenced carriage return must survive unchanged. CR never occurs inside
                // a multi-byte UTF-8 sequence, so the byte search finds every literal one.
                string text = _buffer!.AsSpan(start, length).IndexOf((byte)'\r') < 0
                    ? Encoding.UTF8.GetString(_buffer!, start, length)
                    : DecodeXmlTextWithLineEndings(start, length);
                if (text.IndexOf('&') >= 0) {
                    text = WebUtility.HtmlDecode(text);
                }

                return text;
            }

            private string DecodeXmlTextWithLineEndings(int start, int length) {
                char[] characters = ArrayPool<char>.Shared.Rent(Encoding.UTF8.GetMaxCharCount(length));
                try {
                    int decoded = Encoding.UTF8.GetChars(_buffer!, start, length, characters, 0);
                    int written = NormalizeXmlLineEndings(characters.AsSpan(0, decoded));
                    return new string(characters, 0, written);
                } finally {
                    ArrayPool<char>.Shared.Return(characters);
                }
            }

            /// <summary>
            /// Rewrites CRLF and lone CR as LF in place and returns the normalized length.
            /// </summary>
            private static int NormalizeXmlLineEndings(Span<char> text) {
                int written = text.IndexOf('\r');
                if (written < 0) return text.Length;
                for (int read = written; read < text.Length; read++) {
                    char value = text[read];
                    if (value == '\r') {
                        value = '\n';
                        if (read + 1 < text.Length && text[read + 1] == '\n') read++;
                    }
                    text[written++] = value;
                }
                return written;
            }

            /// <summary>
            /// The rows every index array has room for. Arrays rented with one length can differ: once a size runs out,
            /// the shared pool of .NET Framework hands out the next larger one for some rents and the exact one for others.
            /// </summary>
            private int GetIndexedRowCapacity() {
                int rows = _rowIndexes!.Length;
                if (_unknownRowExtent) rows = Math.Min(rows, Math.Min(_rowContentStarts!.Length, _rowContentEnds!.Length));
                int cells = Math.Min(_valueStarts!.Length, Math.Min(_valueLengths!.Length, _cellKinds!.Length));
                if (_formulaStarts != null) cells = Math.Min(cells, Math.Min(_formulaStarts.Length, _formulaLengths!.Length));
                if (_decodedTags != null) cells = Math.Min(cells, Math.Min(_decodedTags.Length, _decodedValues!.Length));
                return Math.Min(rows, cells / _fieldCount);
            }

            private void EnsureRowCapacity(int required) {
                if (_unknownRowExtent && !UsesCellWindow && (long)required * _fieldCount > RegularIndexedCellBudget) {
                    if ((long)required * _fieldCount > IndexedCellBudget()) PromoteProvisionalIndexToWindow();
                    else EnterIndexBeyondBudget();
                }
                if (UsesCellWindow) {
                    EnsureWindowRowCapacity(required);
                    return;
                }
                int currentCapacity = GetIndexedRowCapacity();
                if (required <= currentCapacity) {
                    return;
                }

                int nextCapacity = Math.Min(ExcelA1.MaxRows, Math.Max(required, checked(currentCapacity * 2)));
                if (_unknownRowExtent) {
                    long budgetRows = IndexedCellBudget() / _fieldCount;
                    long estimatedRows = EstimateUnknownRowCount();
                    if (estimatedRows > nextCapacity && estimatedRows <= budgetRows) {
                        // Growing once to the size the part implies avoids holding two copies of a large index.
                        if (estimatedRows * _fieldCount > RegularIndexedCellBudget) EnterIndexBeyondBudget();
                        nextCapacity = (int)estimatedRows;
                    }
                    nextCapacity = (int)Math.Min(ExcelA1.MaxRows, Math.Min(nextCapacity, budgetRows));
                    GrowRowArray(ref _rowContentStarts, nextCapacity, _rowCount);
                    GrowRowArray(ref _rowContentEnds, nextCapacity, _rowCount);
                }
                GrowRowArray(ref _rowIndexes, nextCapacity, _rowCount);
                int currentCellCount = checked(_rowCount * _fieldCount);
                int nextCellCapacity = checked(nextCapacity * _fieldCount);
                GrowRowArray(ref _valueStarts, nextCellCapacity, currentCellCount);
                GrowRowArray(ref _valueLengths, nextCellCapacity, currentCellCount);
                if (_formulaStarts != null) {
                    GrowRowArray(ref _formulaStarts, nextCellCapacity, currentCellCount);
                    GrowRowArray(ref _formulaLengths, nextCellCapacity, currentCellCount);
                }
                GrowCellKindArray(nextCellCapacity, currentCellCount);
                GrowDecodedValues(nextCellCapacity, currentCellCount);
            }

            /// <summary>Estimates the rows of a worksheet without a declared extent from its part length and the rows read so far.</summary>
            private long EstimateUnknownRowCount() {
                if (_rowCount < 16 || _rowContentEnds == null || _sheetDataContentStart < 0) return 0;
                long partBytes = _expectedLength > 0 ? _expectedLength : _length;
                long rowBytes = (long)_rowContentEnds[_rowCount - 1] - _sheetDataContentStart;
                if (rowBytes <= 0) return 0;
                return (partBytes - _sheetDataContentStart) * _rowCount / rowBytes * 102 / 100 + 16;
            }

            // Preserve an already indexed prefix when only absent trailing cells need clearing.
            private void InitializeMetadataRow(int rowOffset, int firstOrdinal = 0) {
                int start = rowOffset + firstOrdinal;
                int end = rowOffset + _fieldCount;
                if (end - start >= WideMetadataRowCells) {
                    InitializeWideMetadataRow(start, end - start);
                    return;
                }
                for (int i = start; i < end; i++) {
                    _cellKinds![i] = (byte)Utf8CellKind.Missing;
                    _valueStarts![i] = 0;
                    _valueLengths![i] = -1;
                    if (_formulaStarts != null) {
                        _formulaStarts[i] = 0;
                        _formulaLengths![i] = -1;
                    }
                }
            }

            // Below this width the calls cost more than writing the few slots one by one.
            private const int WideMetadataRowCells = 32;

            /// <summary>
            /// Whether missing cells of a row have no start and length: only their kind is reset, and
            /// <see cref="ResetSparseCell"/> prepares each cell the row does contain. Every reader checks the kind first.
            /// </summary>
            private bool UsesSparseRows => _fieldCount >= ExcelSparseRowSlots.MinimumFields;

            private void InitializeWideMetadataRow(int start, int count) {
                _cellKinds.AsSpan(start, count).Fill((byte)Utf8CellKind.Missing);
                if (UsesSparseRows) return;
                _valueStarts.AsSpan(start, count).Clear();
                _valueLengths.AsSpan(start, count).Fill(-1);
                if (_formulaStarts == null) return;
                _formulaStarts.AsSpan(start, count).Clear();
                _formulaLengths.AsSpan(start, count).Fill(-1);
            }

            // The cell indexers write only the parts a cell contains.
            private void ResetSparseCell(int cellIndex) {
                _valueStarts![cellIndex] = 0;
                _valueLengths![cellIndex] = -1;
                if (_formulaStarts == null) return;
                _formulaStarts[cellIndex] = 0;
                _formulaLengths![cellIndex] = -1;
            }

            /// <summary>Returns the next present cell of the current row up to <paramref name="lastOrdinal"/>, or -1.</summary>
            internal int NextPresentOrdinal(int ordinal, int lastOrdinal) {
                EnsureNotDisposed();
                return ExcelSparseRowSlots.NextFilled(_cellKinds.AsSpan(_currentRowOffset, lastOrdinal + 1), ordinal);
            }

            private byte EncodeCellKind(Utf8CellKind kind, int styleIndex) {
                byte encoded = (byte)kind;
                if ((kind == Utf8CellKind.Number || kind == Utf8CellKind.Date) && styleIndex >= 0
                    && _options.DisplayText is { } display && display.IsFormatted((uint)styleIndex)) {
                    encoded |= DisplayFormatCellKindFlag;
                }
                if (kind == Utf8CellKind.Number && styleIndex >= 0 && IsDateStyle(styleIndex)) {
                    encoded |= DateStyleCellKindFlag;
                    if (_owner.Styles.IsDateSystemShiftStyle((uint)styleIndex)) encoded |= CalendarStyleCellKindFlag;
                }
                return encoded;
            }

            private void EnsureFormulaMetadata() {
                if (_formulaStarts != null) {
                    return;
                }

                int capacity = _valueStarts!.Length;
                int[] starts = ExcelArrayPool.RentInts(capacity);
                int[] lengths = ExcelArrayPool.RentInts(capacity);
                int initializedCellCount = GetInitializedFormulaCellCount();
                Array.Clear(starts, 0, initializedCellCount);
                for (int index = 0; index < initializedCellCount; index++) {
                    lengths[index] = -1;
                }
                // A single-pass reader may already inspect published rows; expose initialized arrays only.
                _formulaStarts = starts;
                Volatile.Write(ref _formulaLengths, lengths);
            }

            private void GrowCellKindArray(int capacity, int count) {
                byte[] next = ExcelArrayPool.RentBytes(capacity);
                Array.Copy(_cellKinds!, next, count);
                ExcelArrayPool.Return(_cellKinds!);
                _cellKinds = next;
            }

            private static void GrowRowArray(ref int[]? values, int capacity, int count) {
                int[] next = ExcelArrayPool.RentInts(capacity);
                Array.Copy(values!, next, count);
                ExcelArrayPool.Return(values!);
                values = next;
            }

            private static void ReturnRowArray(ref int[]? values) {
                if (values != null) {
                    ExcelArrayPool.Return(values);
                    values = null;
                }
            }

            private static bool TryParseDouble(ReadOnlySpan<byte> value, out double result) {
                return ExcelUtf8NumberParser.TryParseDouble(value, out result);
            }

            private static bool TryParseInt32(ReadOnlySpan<byte> value, out int result) {
                if (value.Length is > 0 and < 10) {
                    int number = 0;
                    int index = 0;
                    for (; index < value.Length; index++) {
                        uint digit = (uint)(value[index] - '0');
                        if (digit > 9) break;
                        number = number * 10 + (int)digit;
                    }
                    if (index == value.Length) {
                        result = number;
                        return true;
                    }
                }
                ReadOnlySpan<byte> trimmed = TrimAsciiWhitespace(value);
                return Utf8Parser.TryParse(trimmed, out result, out int consumed) && consumed == trimmed.Length;
            }

            private static bool ParseBoolean(ReadOnlySpan<byte> value) {
                return ExcelBooleanCellText.IsTrue(value);
            }

            private static ReadOnlySpan<byte> TrimAsciiWhitespace(ReadOnlySpan<byte> value) {
                int start = 0;
                int end = value.Length;
                while (start < end && IsAsciiWhitespace(value[start])) start++;
                while (end > start && IsAsciiWhitespace(value[end - 1])) end--;
                return value.Slice(start, end - start);
            }

            private static int ParsePositiveInt(byte[] data, int start, int length) {
                if (length <= 0) return 0;
                int value = 0;
                for (int i = 0; i < length; i++) {
                    int digit = data[start + i] - (byte)'0';
                    if ((uint)digit > 9U || value > (int.MaxValue - digit) / 10) return 0;
                    value = (value * 10) + digit;
                }

                return value;
            }

            private static bool TryParseNonNegativeInt(byte[] data, int start, int length, out int value) {
                value = 0;
                if (length <= 0) return false;
                for (int i = 0; i < length; i++) {
                    int digit = data[start + i] - (byte)'0';
                    if ((uint)digit > 9U || value > (int.MaxValue - digit) / 10) {
                        value = 0;
                        return false;
                    }

                    value = (value * 10) + digit;
                }

                return true;
            }

            private static int ParseColumnIndex(byte[] data, int start, int length) {
                int column = 0;
                int position = 0;
                while (position < length) {
                    byte current = data[start + position];
                    int letter = current >= (byte)'a' && current <= (byte)'z'
                        ? current - (byte)'a' + 1
                        : current >= (byte)'A' && current <= (byte)'Z'
                            ? current - (byte)'A' + 1
                            : 0;
                    if (letter == 0) break;
                    if (column > (int.MaxValue - letter) / 26) return 0;
                    column = (column * 26) + letter;
                    position++;
                }

                if (column <= 0 || position >= length) return 0;
                for (; position < length; position++) {
                    byte current = data[start + position];
                    if (current < (byte)'0' || current > (byte)'9') return 0;
                }

                return column;
            }

            private static int ComputeHash(byte[] data, int start, int length) {
                unchecked {
                    uint hash = 2166136261;
                    for (int i = 0; i < length; i++) {
                        hash = (hash ^ data[start + i]) * 16777619;
                    }

                    return (int)hash;
                }
            }

            private int IndexOfAsciiIgnoreCase(int start, int length, string value) {
                int end = start + length - value.Length;
                for (int i = start; i <= end; i++) {
                    if (AsciiEqualsIgnoreCase(i, value.Length, value)) return i;
                }

                return -1;
            }

            private bool AsciiEquals(int start, int length, string value) {
                if (length != value.Length) return false;
                for (int i = 0; i < length; i++) {
                    if (_buffer![start + i] != (byte)value[i]) return false;
                }

                return true;
            }

            private bool AsciiEqualsIgnoreCase(int start, int length, string value) {
                if (length != value.Length) return false;
                for (int i = 0; i < length; i++) {
                    byte current = _buffer![start + i];
                    if (current >= (byte)'A' && current <= (byte)'Z') current = (byte)(current + 32);
                    char expected = value[i];
                    if (expected >= 'A' && expected <= 'Z') expected = (char)(expected + 32);
                    if (current != (byte)expected) return false;
                }

                return true;
            }

            private bool LocalNameEquals(Utf8Tag tag, string name) =>
                AsciiEquals(tag.LocalNameStart, tag.NameEnd - tag.LocalNameStart, name);

            private bool LocalNamesEqual(Utf8Tag first, Utf8Tag second) {
                int firstLength = first.NameEnd - first.LocalNameStart;
                int secondLength = second.NameEnd - second.LocalNameStart;
                return firstLength == secondLength
                    && _buffer!.AsSpan(first.LocalNameStart, firstLength).SequenceEqual(_buffer.AsSpan(second.LocalNameStart, secondLength));
            }

            private bool ContainsByte(int start, int end, byte value) =>
                end > start && _buffer!.AsSpan(start, end - start).IndexOf(value) >= 0;

            private bool ContainsNonWhitespace(int start, int end) {
                for (int i = start; i < end; i++) {
                    if (!IsAsciiWhitespace(_buffer![i])) {
                        return true;
                    }
                }

                return false;
            }

            private int IndexOfSequence(int start, int limit, byte first, byte second) {
                int end = limit - 2;
                for (int i = start; i <= end; i++) {
                    if (_buffer![i] == first && _buffer[i + 1] == second) return i;
                }

                return -1;
            }

            private int IndexOfSequence(int start, int limit, byte first, byte second, byte third) {
                int end = limit - 3;
                for (int i = start; i <= end; i++) {
                    if (_buffer![i] == first && _buffer[i + 1] == second && _buffer[i + 2] == third) return i;
                }

                return -1;
            }

            private static bool IsAsciiWhitespace(byte value) =>
                value == (byte)' ' || value == (byte)'\t' || value == (byte)'\r' || value == (byte)'\n';

            private static bool IsTagNameTerminator(byte value) =>
                IsAsciiWhitespace(value) || value == (byte)'/' || value == (byte)'>';

            private static bool IsAttributeNameTerminator(byte value) =>
                IsAsciiWhitespace(value) || value == (byte)'=' || value == (byte)'/' || value == (byte)'>';

            private void EnsureNotDisposed() {
                if (_disposed) {
                    throw new ObjectDisposedException(nameof(ExcelUtf8RangeRowSource));
                }
            }

            private enum Utf8CellKind : byte {
                Missing,
                Number,
                SharedString,
                InlineString,
                String,
                Boolean,
                Date,
                Error
            }

            private readonly struct Utf8Tag {
                internal Utf8Tag(int start, int end, int nameStart, int nameEnd, int localNameStart, bool isEnd, bool isEmpty) {
                    Start = start;
                    End = end;
                    NameStart = nameStart;
                    NameEnd = nameEnd;
                    LocalNameStart = localNameStart;
                    IsEnd = isEnd;
                    IsEmpty = isEmpty;
                }

                internal int Start { get; }
                internal int End { get; }
                internal int NameStart { get; }
                internal int NameEnd { get; }
                internal int LocalNameStart { get; }
                internal bool IsEnd { get; }
                internal bool IsEmpty { get; }
            }

            private readonly struct Utf8StringCacheEntry {
                internal Utf8StringCacheEntry(int hash, int start, int length, string value) {
                    Hash = hash;
                    Start = start;
                    Length = length;
                    Value = value;
                }

                internal int Hash { get; }
                internal int Start { get; }
                internal int Length { get; }
                internal string? Value { get; }
            }
        }
    }
}
