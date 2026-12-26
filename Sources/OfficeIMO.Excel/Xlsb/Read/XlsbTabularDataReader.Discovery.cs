using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Package;
using System.Buffers.Binary;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace OfficeIMO.Excel.Xlsb.Read {
    internal sealed partial class XlsbTabularDataReader {
        private const int DiscoveryBudgetBatchSize = 1024;

        private static void DiscoverDataColumns(
            XlsbPooledPartStream worksheetPart,
            XlsbImportOptions limits,
            XlsbRecordReadBudget recordBudget,
            XlsbCellReadBudget cellBudget,
            ExcelSerialDateStyle[] dateStyles,
            int sharedStringCount,
            bool treatDatesUsingNumberFormat,
            bool useCachedFormulaResult,
            CancellationToken cancellationToken,
            out int firstColumn,
            out int lastColumn,
            out int firstDataRow,
            out int lastDataRow,
            out XlsbValidatedRowPlan? validatedRowPlan,
            out bool inlineTextFreeOfSurrogates,
            WorksheetInflationProgress? inflation = null,
            XlsbSinglePassGate? gate = null) {
            ArgumentNullException.ThrowIfNull(dateStyles);
            int styleCount = dateStyles.Length;
            firstColumn = int.MaxValue;
            lastColumn = -1;
            firstDataRow = -1;
            lastDataRow = -1;
            validatedRowPlan = null;
            // Lets the reader copy inline text directly; any surrogate keeps the decoder's pairing rules.
            inlineTextFreeOfSurrogates = true;
            int currentRow = -1;
            int previousCellColumn = -1;
            byte[] bytes = worksheetPart.Buffer;
            ref byte data = ref MemoryMarshal.GetReference(bytes.AsSpan());
            int dataLength = worksheetPart.DataLength;
            int position = 0;
            int available = inflation == null ? int.MaxValue : 0;
            {
                bool inSheetData = false;
                bool sawBeginSheetData = false;
                bool sawEndSheetData = false;
                int futureDepth = 0;
                bool sawDimension = false;
                int firstRecordType = -1;
                int lastRecordType = -1;
                int recordsSinceCancellationCheck = 0;
                int pendingRecordBudget = 0;
                int pendingCellBudget = 0;
                var currentRowSpanBounds = new int[32];
                XlsbValidatedRowPlanBuilder? rowPlanBuilder = new XlsbValidatedRowPlanBuilder(treatDatesUsingNumberFormat);
                int currentRowSpanCount = 0;
                // Single-pass reading: the header row fixes the schema, and later cells outside it are flagged.
                int dimensionFirstColumn = 0;
                int dimensionLastColumn = -1;
                bool schemaFixed = false;
                int schemaFirstColumn = 0;
                int schemaLastColumn = -1;
                cancellationToken.ThrowIfCancellationRequested();
                // Discovery is the full-buffer validation pass. Fuse BIFF12 framing with the
                // common fixed-cell checks so large worksheets are validated once without a
                // method dispatch and record-object path for every cell.
                while (position < dataLength) {
                    if (position > available - 6) {
                        int headerEnd = position + Math.Min(6, dataLength - position);
                        available = inflation!.WaitForAvailable(headerEnd, cancellationToken);
                    }
                    int recordOffset = position;
                    int firstTypeByte = Unsafe.Add(ref data, position++);
                    int recordType = firstTypeByte & 0x7F;
                    if ((firstTypeByte & 0x80) != 0) {
                        if (position == dataLength) {
                            throw new EndOfStreamException(
                                "The BIFF12 stream ended inside the record type header.");
                        }
                        int secondTypeByte = Unsafe.Add(ref data, position++);
                        recordType |= (secondTypeByte & 0x7F) << 7;
                        if (recordType < 128) {
                            throw new InvalidDataException(
                                "The BIFF12 record type uses a non-canonical two-byte encoding.");
                        }
                    }

                    if (position == dataLength) {
                        throw new EndOfStreamException(
                            "The BIFF12 stream ended inside the record size header.");
                    }
                    int sizeByte = Unsafe.Add(ref data, position++);
                    int recordSize = sizeByte & 0x7F;
                    if ((sizeByte & 0x80) != 0) {
                        bool complete = false;
                        for (int sizeIndex = 1; sizeIndex < 4; sizeIndex++) {
                            if (position == dataLength) {
                                throw new EndOfStreamException(
                                    "The BIFF12 stream ended inside the record size header.");
                            }
                            sizeByte = Unsafe.Add(ref data, position++);
                            recordSize |= (sizeByte & 0x7F) << (sizeIndex * 7);
                            if ((sizeByte & 0x80) == 0) {
                                complete = true;
                                break;
                            }
                        }
                        if (!complete) {
                            throw new InvalidDataException(
                                "The BIFF12 record size header is invalid.");
                        }
                    }
                    if (recordSize > limits.MaxRecordBytes) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxRecordBytes", limits.MaxRecordBytes,
                            message: $"The BIFF12 record at offset {recordOffset} declares {recordSize} payload bytes, exceeding the configured limit of {limits.MaxRecordBytes} bytes.");
                    }
                    if (recordSize > dataLength - position) {
                        throw new EndOfStreamException(
                            $"The BIFF12 record at offset {recordOffset} declares {recordSize} payload bytes but only {dataLength - position} remain.");
                    }
                    int payloadOffset = position;
                    position += recordSize;
                    if (position > available) available = inflation!.WaitForAvailable(position, cancellationToken);

                    pendingRecordBudget++;
                    if (pendingRecordBudget == DiscoveryBudgetBatchSize) {
                        recordBudget.Consume(pendingRecordBudget);
                        pendingRecordBudget = 0;
                    }
                    if (firstRecordType < 0) {
                        firstRecordType = recordType;
                    }
                    lastRecordType = recordType;
                    recordsSinceCancellationCheck++;
                    if ((recordsSinceCancellationCheck & 1023) == 0) {
                        cancellationToken.ThrowIfCancellationRequested();
                    }

                    if (!inSheetData && (futureDepth != 0 || recordType == XlsbFutureRecord.BrtFRTBegin)) {
                        // A future record block may hold any record, which then isn't part of the worksheet's own content.
                        if (recordType == XlsbFutureRecord.BrtFRTBegin) futureDepth++;
                        else if (recordType == XlsbFutureRecord.BrtFRTEnd) futureDepth--;
                        continue;
                    }
                    if (recordType == BrtWsDim) {
                        if (sawDimension) {
                            throw new InvalidDataException(
                                "The XLSB worksheet contains more than one BrtWsDim record.");
                        }
                        if (sawBeginSheetData) {
                            throw new InvalidDataException(
                                "The XLSB worksheet contains a misplaced BrtWsDim record.");
                        }

                        ReadWorksheetDimension(
                            new XlsbRecordSlice(
                                bytes,
                                recordOffset,
                                recordType,
                                payloadOffset,
                                recordSize),
                            out dimensionFirstColumn,
                            out dimensionLastColumn);
                        sawDimension = true;
                        continue;
                    }
                    if (recordType == BrtBeginSheetData) {
                        if (sawBeginSheetData) {
                            throw new InvalidDataException(
                                "The XLSB worksheet contains duplicate or nested BrtBeginSheetData records.");
                        }

                        sawBeginSheetData = true;
                        inSheetData = true;
                        continue;
                    }
                    if (recordType == BrtEndSheetData) {
                        if (!inSheetData) {
                            throw new InvalidDataException(
                                "The XLSB worksheet contains BrtEndSheetData without a matching BrtBeginSheetData record.");
                        }

                        if (previousCellColumn > lastColumn) {
                            lastColumn = previousCellColumn;
                        }
                        if (gate != null) {
                            if (!schemaFixed && firstDataRow >= 0) {
                                FixSinglePassSchema(gate, firstColumn, lastColumn, firstDataRow,
                                    dimensionFirstColumn, dimensionLastColumn, out schemaFirstColumn, out schemaLastColumn);
                                schemaFixed = true;
                            }
                            gate.PublishRowBoundary(position, int.MaxValue);
                        }
                        sawEndSheetData = true;
                        inSheetData = false;
                        currentRow = -1;
                        continue;
                    }
                    if (!inSheetData) {
                        if (recordType == BrtRowHdr || IsCellRecord(recordType)) {
                            throw new InvalidDataException(
                                $"The XLSB row or cell record at offset {recordOffset} appears outside BrtBeginSheetData/BrtEndSheetData.");
                        }

                        continue;
                    }
                    if (recordType == BrtRowHdr) {
                        if (previousCellColumn > lastColumn) {
                            lastColumn = previousCellColumn;
                        }
                        int nextRow = recordSize == SingleSpanRowHeaderSize
                            && TryReadSingleSpanRowHeader(ref Unsafe.Add(ref data, payloadOffset),
                                out int headerRow, out int spanFirstColumn, out int spanLastColumn)
                            ? StoreSingleSpan(currentRowSpanBounds, spanFirstColumn, spanLastColumn,
                                headerRow, out currentRowSpanCount)
                            : ValidateRowHeader(
                                new XlsbRecordSlice(
                                    bytes,
                                    recordOffset,
                                    recordType,
                                    payloadOffset,
                                    recordSize),
                                currentRowSpanBounds,
                                out currentRowSpanCount);
                        if (currentRow >= 0 && nextRow <= currentRow) {
                            throw new InvalidDataException(
                                $"The XLSB worksheet contains non-increasing row index {nextRow} after header row {currentRow}.");
                        }

                        if (gate != null) {
                            // The header row is the first row with cells; it ends at the next row header.
                            if (!schemaFixed && firstDataRow >= 0) {
                                FixSinglePassSchema(gate, firstColumn, lastColumn, firstDataRow,
                                    dimensionFirstColumn, dimensionLastColumn, out schemaFirstColumn, out schemaLastColumn);
                                schemaFixed = true;
                            }
                            gate.PublishRowBoundary(position, currentRow);
                        }
                        currentRow = nextRow;
                        previousCellColumn = -1;
                        rowPlanBuilder = rowPlanBuilder?.BeginRow(nextRow, position);
                        continue;
                    }
                    if (!IsCellRecord(recordType)) {
                        continue;
                    }
                    if (currentRow < 0) {
                        throw new InvalidDataException(
                            $"The XLSB cell record at offset {recordOffset} appears before a row header.");
                    }

                    pendingCellBudget++;
                    if (pendingCellBudget == DiscoveryBudgetBatchSize) {
                        cellBudget.Consume(pendingCellBudget);
                        pendingCellBudget = 0;
                    }
                    if (!useCachedFormulaResult) {
                        EnsureFormulaModeSupported(recordType, useCachedFormulaResult);
                    }
                    int column;
                    ExcelSerialDateStyle dateStyle = ExcelSerialDateStyle.None;
                    if (recordSize >= sizeof(int) + sizeof(uint)
                        && recordType is >= BrtCellBlank and <= BrtCellIsst) {
                        ref byte payload = ref Unsafe.Add(ref data, payloadOffset);
                        column = Unsafe.ReadUnaligned<int>(ref payload);
                        uint styleIndex = Unsafe.ReadUnaligned<uint>(
                            ref Unsafe.Add(ref payload, sizeof(int))) & 0x00FFFFFFU;
                        if (styleIndex >= styleCount) {
                            throw new InvalidDataException(
                                $"The XLSB cell record at offset {recordOffset} refers to missing cell format " +
                                $"{styleIndex}; the styles part exposes {styleCount} format(s).");
                        }
                        dateStyle = treatDatesUsingNumberFormat && recordType is BrtCellRk or BrtCellReal
                            ? dateStyles[styleIndex] : ExcelSerialDateStyle.None;

                        int valueBytes = recordSize - sizeof(int) - sizeof(uint);
                        bool validFixedPayload = recordType switch {
                            BrtCellBlank => true,
                            BrtCellRk => valueBytes >= sizeof(uint),
                            BrtCellError or BrtCellBool => valueBytes >= sizeof(byte),
                            BrtCellReal => valueBytes >= sizeof(double),
                            BrtCellIsst => valueBytes >= sizeof(uint),
                            // A fitting inline string; any other shape keeps the cursor's exact errors.
                            BrtCellSt => valueBytes >= sizeof(uint)
                                && Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref payload, sizeof(int) + sizeof(uint))) is uint characters
                                && characters <= (long)limits.MaxStringCharacters
                                && characters <= (uint)(valueBytes - sizeof(uint)) / sizeof(char),
                            _ => false
                        };
                        if (validFixedPayload && recordType == BrtCellSt && inlineTextFreeOfSurrogates) {
                            int characterCount = (int)Unsafe.ReadUnaligned<uint>(
                                ref Unsafe.Add(ref payload, sizeof(int) + sizeof(uint)));
                            inlineTextFreeOfSurrogates = !XlsbWideText.ContainsSurrogate(
                                bytes, payloadOffset + sizeof(int) + sizeof(uint) + sizeof(uint),
                                characterCount * sizeof(char));
                        }
                        if (validFixedPayload && recordType == BrtCellIsst) {
                            uint sharedStringIndex = Unsafe.ReadUnaligned<uint>(
                                ref Unsafe.Add(ref payload, sizeof(int) + sizeof(uint)));
                            if (sharedStringIndex >= sharedStringCount) {
                                throw new InvalidDataException(
                                    $"The XLSB cell record at offset {recordOffset} refers to missing shared string " +
                                    $"{sharedStringIndex}; the shared-string part exposes {sharedStringCount} item(s).");
                            }
                        }
                        if (!validFixedPayload) {
                            if (recordType == BrtCellSt) inlineTextFreeOfSurrogates = false;
                            column = ValidateCellPayloadStructure(
                                new XlsbRecordSlice(
                                    bytes,
                                    recordOffset,
                                    recordType,
                                    payloadOffset,
                                    recordSize),
                                styleCount,
                                sharedStringCount,
                                limits.MaxStringCharacters);
                        }
                    } else {
                        if (recordType == BrtCellRString) inlineTextFreeOfSurrogates = false;
                        column = ValidateCellPayloadStructure(
                            new XlsbRecordSlice(
                                bytes,
                                recordOffset,
                                recordType,
                                payloadOffset,
                                recordSize),
                            styleCount,
                            sharedStringCount,
                            limits.MaxStringCharacters);
                    }
                    if (column < 0 || column >= ExcelA1.MaxColumns) {
                        throw new InvalidDataException(
                            $"The XLSB cell record at offset {recordOffset} contains invalid column index {column}.");
                    }
                    bool firstCellInRow = previousCellColumn < 0;
                    if (!firstCellInRow && column <= previousCellColumn) {
                        throw new InvalidDataException(
                            $"The XLSB cell record at offset {recordOffset} is duplicated or out of order within its row.");
                    }
                    previousCellColumn = column;
                    rowPlanBuilder?.ObserveCell(
                        recordType,
                        payloadOffset,
                        recordSize,
                        column,
                        dateStyle);
                    bool covered = currentRowSpanCount == 1
                        ? currentRowSpanBounds[0] <= column && column <= currentRowSpanBounds[1]
                        : IsCoveredByRowSpan(currentRowSpanBounds, currentRowSpanCount, column);
                    if (!covered) {
                        throw new InvalidDataException(
                            $"The XLSB cell record at offset {recordOffset} for column {column} is not covered by its BrtRowHdr column spans.");
                    }

                    if (firstCellInRow) {
                        if (firstDataRow < 0) {
                            firstDataRow = currentRow;
                        }
                        lastDataRow = currentRow;
                        if (column < firstColumn) {
                            firstColumn = column;
                        }
                        gate?.ObserveDataRow(currentRow);
                    }
                    if (schemaFixed && (column < schemaFirstColumn || column > schemaLastColumn)) {
                        gate!.MarkOutOfSchema(currentRow);
                    }
                }

                cancellationToken.ThrowIfCancellationRequested();
                recordBudget.Consume(pendingRecordBudget);
                cellBudget.Consume(pendingCellBudget);
                if (firstRecordType != BrtBeginSheet
                    || lastRecordType != BrtEndSheet) {
                    throw new InvalidDataException(
                        "The XLSB worksheet is missing its outer BrtBeginSheet/BrtEndSheet boundaries.");
                }
                if (futureDepth != 0) {
                    throw new InvalidDataException(
                        "The XLSB worksheet contains an unterminated future record block.");
                }
                if (!sawBeginSheetData) {
                    throw new InvalidDataException(
                        "The XLSB worksheet does not contain the required BrtBeginSheetData record.");
                }
                if (!sawEndSheetData) {
                    throw new InvalidDataException(
                        "The XLSB worksheet ended before the required BrtEndSheetData record.");
                }
                validatedRowPlan = rowPlanBuilder?.Build();
            }
        }

        /// <summary>
        /// Fixes the columns a single-pass reader returns. The default reader spans the declared dimension's
        /// first column, the header row and every cell; with only the header row read so far that span is
        /// the dimension's first column through the header's last cell. A later cell outside it is flagged.
        /// </summary>
        private static void FixSinglePassSchema(XlsbSinglePassGate gate, int headerFirstColumn, int headerLastColumn,
            int headerRow, int dimensionFirstColumn, int dimensionLastColumn, out int schemaFirstColumn, out int schemaLastColumn) {
            schemaFirstColumn = dimensionLastColumn >= dimensionFirstColumn
                ? Math.Min(dimensionFirstColumn, headerFirstColumn)
                : headerFirstColumn;
            schemaLastColumn = headerLastColumn;
            gate.FixSchema(headerFirstColumn, headerLastColumn, headerRow);
        }

        private const int SingleSpanRowHeaderSize = 17 + 8;

        /// <summary>
        /// Accepts exactly the one-span row headers <see cref="ValidateRowHeader"/> accepts, without
        /// building a record slice. Anything else, including every invalid header, takes the full
        /// validator so its errors are unchanged.
        /// </summary>
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static bool TryReadSingleSpanRowHeader(ref byte payload, out int rowIndex,
            out int firstColumn, out int lastColumn) {
            uint row = Unsafe.ReadUnaligned<uint>(ref payload);
            uint first = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref payload, 17));
            uint last = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref payload, 21));
            rowIndex = (int)row;
            firstColumn = (int)first;
            lastColumn = (int)last;
            return row < ExcelA1.MaxRows
                && (Unsafe.Add(ref payload, 10) & 0xFC) == 0
                && (Unsafe.Add(ref payload, 11) & 0x80) == 0
                && (Unsafe.Add(ref payload, 12) & 0xFE) == 0
                && Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref payload, 13)) == 1
                && first <= last
                && last < ExcelA1.MaxColumns
                && first / 1024U == last / 1024U;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static int StoreSingleSpan(int[] spanBounds, int firstColumn, int lastColumn,
            int rowIndex, out int spanCount) {
            spanBounds[0] = firstColumn;
            spanBounds[1] = lastColumn;
            spanCount = 1;
            return rowIndex;
        }

        private static bool IsCoveredByRowSpan(int[] spanBounds, int spanCount, int column) {
            for (int index = 0; index < spanCount; index++) {
                int offset = index * 2;
                if (spanBounds[offset] <= column && column <= spanBounds[offset + 1]) {
                    return true;
                }
            }
            return false;
        }

        private static void ReadWorksheetDimension(
            XlsbRecordSlice record,
            out int firstColumn,
            out int lastColumn) {
            if (record.Size != 16) {
                throw new InvalidDataException(
                    $"The BrtWsDim record at offset {record.RecordOffset} has invalid payload length {record.Size}.");
            }

            var cursor = record.CreateCursor();
            uint firstRow = cursor.ReadUInt32();
            uint lastRow = cursor.ReadUInt32();
            uint firstColumnValue = cursor.ReadUInt32();
            uint lastColumnValue = cursor.ReadUInt32();
            if (firstRow > lastRow
                || lastRow >= ExcelA1.MaxRows
                || firstColumnValue > lastColumnValue
                || lastColumnValue >= ExcelA1.MaxColumns) {
                throw new InvalidDataException(
                    $"The BrtWsDim record at offset {record.RecordOffset} contains an invalid worksheet range.");
            }

            firstColumn = checked((int)firstColumnValue);
            lastColumn = checked((int)lastColumnValue);
        }

        private static int ValidateCellPayloadStructure(
            XlsbRecordSlice record,
            int styleCount,
            int sharedStringCount,
            int maxStringCharacters) {
            if (record.Size >= sizeof(int) + sizeof(uint)) {
                byte[] bytes = record.Bytes;
                int position = record.PayloadOffset;
                int column = BinaryPrimitives.ReadInt32LittleEndian(
                    bytes.AsSpan(position, sizeof(int)));
                uint styleIndex = BinaryPrimitives.ReadUInt32LittleEndian(
                    bytes.AsSpan(position + sizeof(int), sizeof(uint))) & 0x00FFFFFFU;
                if (styleIndex >= styleCount) {
                    throw new InvalidDataException(
                        $"The XLSB cell record at offset {record.RecordOffset} refers to missing cell format " +
                        $"{styleIndex}; the styles part exposes {styleCount} format(s).");
                }

                int valuePosition = position + sizeof(int) + sizeof(uint);
                int valueBytes = record.Size - sizeof(int) - sizeof(uint);
                switch (record.Type) {
                    case BrtCellBlank:
                        return column;
                    case BrtCellRk:
                    case BrtCellIsst:
                        if (valueBytes >= sizeof(uint)) {
                            if (record.Type == BrtCellIsst) {
                                uint sharedStringIndex = BinaryPrimitives.ReadUInt32LittleEndian(
                                    bytes.AsSpan(valuePosition, sizeof(uint)));
                                if (sharedStringIndex >= sharedStringCount) {
                                    throw new InvalidDataException(
                                        $"The XLSB cell record at offset {record.RecordOffset} refers to missing shared string " +
                                        $"{sharedStringIndex}; the shared-string part exposes {sharedStringCount} item(s).");
                                }
                            }
                            return column;
                        }
                        break;
                    case BrtCellError:
                    case BrtCellBool:
                        if (valueBytes >= sizeof(byte)) {
                            return column;
                        }
                        break;
                    case BrtCellReal:
                        if (valueBytes >= sizeof(double)) {
                            return column;
                        }
                        break;
                }
            }

            try {
                var cursor = record.CreateCursor();
                int column = cursor.ReadInt32();
                uint styleIndex = cursor.ReadUInt32() & 0x00FFFFFFU;
                if (styleIndex >= styleCount) {
                    throw new InvalidDataException(
                        $"The XLSB cell record at offset {record.RecordOffset} refers to missing cell format " +
                        $"{styleIndex}; the styles part exposes {styleCount} format(s).");
                }
                switch (record.Type) {
                    case BrtCellBlank:
                        break;
                    case BrtCellRk:
                        cursor.ReadUInt32();
                        break;
                    case BrtCellIsst:
                        uint sharedStringIndex = cursor.ReadUInt32();
                        if (sharedStringIndex >= sharedStringCount) {
                            throw new InvalidDataException(
                                $"The XLSB cell record at offset {record.RecordOffset} refers to missing shared string " +
                                $"{sharedStringIndex}; the shared-string part exposes {sharedStringCount} item(s).");
                        }
                        break;
                    case BrtCellError:
                    case BrtCellBool:
                        cursor.ReadByte();
                        break;
                    case BrtCellReal:
                        cursor.ReadDouble();
                        break;
                    case BrtCellSt:
                        cursor.ValidateWideString(maxStringCharacters);
                        break;
                    case BrtCellRString:
                        cursor.ReadByte();
                        cursor.ValidateWideString(maxStringCharacters);
                        break;
                    case BrtFmlaString:
                        cursor.ValidateWideString(maxStringCharacters);
                        ValidateFormulaPayloadTail(record, ref cursor);
                        break;
                    case BrtFmlaNum:
                        cursor.ReadDouble();
                        ValidateFormulaPayloadTail(record, ref cursor);
                        break;
                    case BrtFmlaBool:
                    case BrtFmlaError:
                        cursor.ReadByte();
                        ValidateFormulaPayloadTail(record, ref cursor);
                        break;
                    default:
                        throw new InvalidOperationException(
                            $"Unsupported XLSB cell record type {record.Type}.");
                }

                return column;
            } catch (EndOfStreamException exception) {
                throw new InvalidDataException(
                    $"The XLSB cell record at offset {record.RecordOffset} is truncated.",
                    exception);
            }
        }
    }
}
