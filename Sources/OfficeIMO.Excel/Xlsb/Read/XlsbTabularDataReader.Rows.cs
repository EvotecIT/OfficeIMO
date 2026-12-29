using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace OfficeIMO.Excel.Xlsb.Read {
    internal sealed partial class XlsbTabularDataReader {
        /// <summary>A row that can span far more columns than it fills is cleared, sampled and copied by its filled cells.</summary>
        private bool UsesSparseRows => _kinds.Length >= ExcelSparseRowSlots.MinimumFields;

        private int NextFilledOrdinal(int start) {
            XlsbTabularValueKind[] kinds = _kinds;
            if ((uint)start < (uint)kinds.Length && kinds[start] != XlsbTabularValueKind.Empty) return start;
            return ExcelSparseRowSlots.NextFilled(MemoryMarshal.AsBytes(kinds.AsSpan()), start);
        }

        /// <summary>Clears the filled cells one by one. A fuller row is left to the block clears, which are faster for it.</summary>
        private bool TryResetFilledCells() {
            int remaining = _kinds.Length / 16;
            for (int ordinal = NextFilledOrdinal(0); ordinal >= 0; ordinal = NextFilledOrdinal(ordinal + 1)) {
                if (remaining-- == 0) {
                    _customValues.AsSpan().Clear();
                    return false;
                }
                _kinds[ordinal] = XlsbTabularValueKind.Empty;
                _strings[ordinal] = null;
                _customValues[ordinal] = null;
                ResetUtf8TextCell(ordinal);
            }
            return true;
        }

#if !NET8_0_OR_GREATER
        private void ResetRowState() {
            if (UsesSparseRows && TryResetFilledCells()) return;
            ResetUtf8TextState();
            _kinds.AsSpan().Clear();
            _strings.AsSpan().Clear();
        }
#endif

        private bool ReadCurrentRowRecordsFast() {
            bool checkCancellation = CanCancelCurrentRead;
            byte[] bytes = _records.Buffer;
            // Discovery validated every record boundary in this immutable buffer.
            ref byte data = ref MemoryMarshal.GetReference(bytes.AsSpan());
            int position = _records.Position;
            int length = _records.Length;
            while (position < length || ExtendStreamedRecords(position) && position < (length = _records.Length)) {
                int firstTypeByte = Unsafe.Add(ref data, position++);
                int recordType = firstTypeByte & 0x7F;
                if ((firstTypeByte & 0x80) != 0) {
                    recordType |= (Unsafe.Add(ref data, position++) & 0x7F) << 7;
                }

                int current = Unsafe.Add(ref data, position++);
                int recordSize = current & 0x7F;
                if ((current & 0x80) != 0) {
                    current = Unsafe.Add(ref data, position++);
                    recordSize |= (current & 0x7F) << 7;
                    if ((current & 0x80) != 0) {
                        current = Unsafe.Add(ref data, position++);
                        recordSize |= (current & 0x7F) << 14;
                        if ((current & 0x80) != 0) {
                            current = Unsafe.Add(ref data, position++);
                            recordSize |= (current & 0x7F) << 21;
                        }
                    }
                }

                int payloadOffset = position;
                position += recordSize;
                if (checkCancellation) {
                    CheckCancellation();
                }
                if (recordType == BrtRowHdr) {
                    int rowIndex = Unsafe.ReadUnaligned<int>(ref Unsafe.Add(ref data, payloadOffset));
                    if (rowIndex <= _lastDataRow || IncludesStreamedRow(rowIndex)) {
                        _pendingRowIndex = rowIndex;
                        _hasPendingRow = true;
                        _records.Position = position;
                        return true;
                    }
                    continue;
                }
                if (recordType == BrtEndSheetData) {
                    _reachedEndSheetData = true;
                    _records.Position = position;
                    return true;
                }
                switch (recordType) {
                    case BrtCellRk:
                        StoreValidatedRkCell(bytes, payloadOffset);
                        break;
                    case BrtCellReal:
                        StoreValidatedRealCell(bytes, payloadOffset);
                        break;
                    case BrtCellIsst:
                        StoreValidatedSharedStringCell(bytes, payloadOffset);
                        break;
                    case BrtCellSt:
                        StoreValidatedInlineTextCell(bytes, payloadOffset);
                        break;
                    default:
                        if (IsCellRecord(recordType)) {
                            StoreCellFast(bytes, recordType, payloadOffset);
                        }
                        break;
                }
            }

            _records.Position = position;
            return false;
        }

        private bool ReadCurrentRowRecordsConverted() {
            bool checkCancellation = CanCancelCurrentRead;
            while (_records.TryReadValidated(out XlsbRecordSlice record)) {
                if (checkCancellation) {
                    CheckCancellation();
                }
                if (record.Type == BrtRowHdr) {
                    if (TrySetPendingRow(record)) {
                        return true;
                    }
                    continue;
                }
                if (record.Type == BrtEndSheetData) {
                    _reachedEndSheetData = true;
                    return true;
                }
                if (IsCellRecord(record.Type)) {
                    StoreCell(record);
                }
            }
            return false;
        }
    }
}
