using System.Buffers;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed class PstWriterTableRow {
    internal PstWriterTableRow(uint rowId, IEnumerable<MapiProperty> properties) {
        RowId = rowId;
        Properties = properties == null
            ? Array.Empty<MapiProperty>()
            : properties.Where(item => item != null).ToArray();
    }

    internal uint RowId { get; }
    internal IReadOnlyList<MapiProperty> Properties { get; }
}

internal static class PstTableContextWriter {
    internal const int MaxColumns = byte.MaxValue;
    private const int MaximumBlockPayload = 8176;
    private const uint RowMatrixNid = 0x3F;

    internal static PstWriterContextResult Write(PstWriterFile file,
        IEnumerable<PstWriterTableRow> sourceRows, int codePage,
        IReadOnlyCollection<MapiProperty> requiredColumns,
        Action<EmailDiagnostic>? reportDiagnostic, string location) =>
        Write(file, sourceRows, codePage, new PstWriterTableLayout(requiredColumns), reportDiagnostic, location);

    internal static PstWriterContextResult Write(PstWriterFile file,
        IEnumerable<PstWriterTableRow> sourceRows, int codePage, PstWriterTableLayout layout,
        Action<EmailDiagnostic>? reportDiagnostic, string location) {
        PstWriterTableLayout.Column[] columns = layout.Columns;
        if (columns.Length > MaxColumns) {
            throw new NotSupportedException("A PST Table Context cannot contain more than 255 columns.");
        }
        int rowSize = layout.RowSize;
        if (rowSize > MaximumBlockPayload) {
            throw new NotSupportedException("A PST table row exceeds the supported Unicode block size.");
        }
        int rowsPerFullBlock = MaximumBlockPayload / rowSize;

        using var heap = new PstWriterHeap(0x7C, file.CreateTemporaryIndexPath("table-heap"));
        var info = new byte[22 + columns.Length * 8];
        uint infoHid = heap.Add(info);
        var rowIndexHeader = new byte[8];
        uint rowIndexHeaderHid = heap.Add(rowIndexHeader);
        int rowCount = 0;
        ulong rowMatrixBid = 0;
        long dataLength = 0;
        byte[] matrixBlock = ArrayPool<byte>.Shared.Rent(MaximumBlockPayload);
        PstWriterWorkingFile? matrix = null;
        PstWriterWorkingFile? rowIndex = null;
        PstWriterSubnodeJournal? subnodes = null;
        try {
            Array.Clear(matrixBlock, 0, MaximumBlockPayload);
            int rowsInBlock = 0;
            uint previousRowId = 0;
            uint nextLocalIndex = 2;
            var values = new Dictionary<uint, MapiProperty>();
            var indexRecord = new byte[8];
            foreach (PstWriterTableRow row in sourceRows) {
                if (rowCount > 0 && row.RowId <= previousRowId) {
                    throw new InvalidDataException(
                        "Streaming PST table rows must have unique ascending row identifiers.");
                }
                previousRowId = row.RowId;
                values.Clear();
                foreach (MapiProperty property in row.Properties) values[property.PropertyTag] = property;
                if (rowsInBlock == rowsPerFullBlock) {
                    // The rows follow the values of the whole table, so finished blocks wait in a working file.
                    matrix ??= file.CreateTemporary("table-matrix");
                    matrix.Write(matrixBlock, 0, MaximumBlockPayload);
                    Array.Clear(matrixBlock, 0, MaximumBlockPayload);
                    rowsInBlock = 0;
                }
                int rowOffset = rowsInBlock * rowSize;
                foreach (PstWriterTableLayout.Column column in columns) {
                    int destination = rowOffset + column.DataOffset;
                    if (column.PropertyTag == PstWriterTableLayout.RowIdTag) {
                        EmailBinary.WriteUInt32(matrixBlock, destination, row.RowId);
                    } else if (values.TryGetValue(column.PropertyTag, out MapiProperty? property)) {
                        byte[]? variable;
                        try {
                            variable = EncodeCell(property, codePage, matrixBlock, destination);
                        } catch (Exception exception) when (exception is ArgumentException ||
                            exception is InvalidCastException || exception is FormatException ||
                            exception is OverflowException || exception is NotSupportedException) {
                            reportDiagnostic?.Invoke(EmailDiagnostic.ForStore(
                                "EMAIL_STORE_PST_WRITE_TABLE_CELL_OMITTED",
                                string.Concat("Table property 0x",
                                    property.PropertyTag.ToString("X8", CultureInfo.InvariantCulture),
                                    " was omitted: ", exception.Message),
                                OfficeDiagnosticSeverity.Warning, location));
                            continue;
                        }
                        if (variable != null) {
                            uint hnid = 0;
                            if (variable.Length > PstWriterHeap.MaximumAllocationBytes) {
                                hnid = checked((nextLocalIndex++ << 5) | 0x1FU);
                                subnodes ??= new PstWriterSubnodeJournal(file.CreateTemporary("table-subnodes"));
                                subnodes.Add(new PstWriterSubnode(hnid, file.WriteDataTree(variable)));
                                dataLength += variable.Length;
                            } else if (variable.Length > 0) {
                                hnid = heap.Add(variable);
                            }
                            EmailBinary.WriteUInt32(matrixBlock, destination, hnid);
                        }
                    } else if (column.PropertyTag != PstWriterTableLayout.RowVersionTag) {
                        continue;
                    }
                    matrixBlock[rowOffset + layout.OneByteEnd + column.BitIndex / 8] |=
                        checked((byte)(1 << (7 - column.BitIndex % 8)));
                }

                EmailBinary.WriteUInt32(indexRecord, 0, row.RowId);
                EmailBinary.WriteUInt32(indexRecord, 4, checked((uint)rowCount));
                rowIndex ??= file.CreateTemporary("table-row-index");
                rowIndex.Write(indexRecord, 0, indexRecord.Length);
                rowCount = checked(rowCount + 1);
                rowsInBlock++;
            }

            if (matrix != null) {
                matrix.Write(matrixBlock, 0, rowsInBlock * rowSize);
                matrix.Position = 0;
                rowMatrixBid = file.WriteDataTree(matrix, out long matrixLength);
                dataLength += matrixLength;
            } else if (rowCount > 0) {
                rowMatrixBid = file.WriteDataTree(matrixBlock, rowsInBlock * rowSize);
                dataLength += rowsInBlock * rowSize;
            }
            if (rowIndex != null) rowIndex.Position = 0;
            PstWriterBth.Complete(heap, rowIndexHeader, 4, 4, rowIndex ?? Stream.Null, rowCount);

            info[0] = 0x7C;
            info[1] = checked((byte)columns.Length);
            EmailBinary.WriteUInt16(info, 2, layout.DataEnd);
            EmailBinary.WriteUInt16(info, 4, layout.TwoByteEnd);
            EmailBinary.WriteUInt16(info, 6, layout.OneByteEnd);
            EmailBinary.WriteUInt16(info, 8, rowSize);
            EmailBinary.WriteUInt32(info, 10, rowIndexHeaderHid);
            EmailBinary.WriteUInt32(info, 14, rowCount == 0 ? 0 : RowMatrixNid);
            EmailBinary.WriteUInt32(info, 18, 0);
            for (int index = 0; index < columns.Length; index++) {
                PstWriterTableLayout.Column column = columns[index];
                int offset = 22 + index * 8;
                EmailBinary.WriteUInt32(info, offset, column.PropertyTag);
                EmailBinary.WriteUInt16(info, offset + 4, column.DataOffset);
                info[offset + 6] = checked((byte)column.Size);
                info[offset + 7] = checked((byte)column.BitIndex);
            }

            ulong dataBid = heap.Write(file, infoHid);
            ulong subnodeBid = PstWriterSubnodeTree.WriteSorted(file, EnumerateTableSubnodes(rowCount, rowMatrixBid, subnodes),
                (subnodes?.Count ?? 0) + (rowCount == 0 ? 0 : 1));
            return new PstWriterContextResult(dataBid, subnodeBid, checked(dataLength + heap.SerializedLength));
        } finally {
            ArrayPool<byte>.Shared.Return(matrixBlock);
            matrix?.Dispose();
            rowIndex?.Dispose();
            subnodes?.Dispose();
        }
    }

    private static IEnumerable<PstWriterSubnode> EnumerateTableSubnodes(int rowCount,
        ulong rowMatrixBid, PstWriterSubnodeJournal? values) {
        if (rowCount > 0) yield return new PstWriterSubnode(RowMatrixNid, rowMatrixBid);
        if (values == null) yield break;
        foreach (PstWriterSubnode value in values.ReadAll()) yield return value;
    }

    /// <summary>Whether a cell of this type is stored in the row itself rather than in the heap or a subnode.</summary>
    internal static bool IsStoredInRow(MapiPropertyType type) {
        switch (type) {
            case MapiPropertyType.Integer16:
            case MapiPropertyType.Integer32:
            case MapiPropertyType.ErrorCode:
            case MapiPropertyType.Floating32:
            case MapiPropertyType.Boolean:
            case MapiPropertyType.Currency:
            case MapiPropertyType.Integer64:
            case MapiPropertyType.Floating64:
            case MapiPropertyType.FloatingTime:
            case MapiPropertyType.Time:
                return true;
            default:
                return false;
        }
    }

    /// <summary>The row version given to a row whose source has none.</summary>
    internal static MapiProperty CreateRowVersion() => new MapiProperty(
        MapiKnownProperties.PidTag.LtpRowVer.PropertyId!.Value, MapiKnownProperties.PidTag.LtpRowVer.PreferredType, 0);

    /// <summary>Writes a cell that is stored in its row, or returns the value of one that is stored outside it.</summary>
    private static byte[]? EncodeCell(MapiProperty property, int codePage, byte[] row, int destination) {
        switch (property.PropertyType) {
            case MapiPropertyType.Integer16:
                EmailBinary.WriteUInt16(row, destination,
                    Convert.ToInt16(property.Value ?? 0, CultureInfo.InvariantCulture));
                return null;
            case MapiPropertyType.Integer32:
            case MapiPropertyType.ErrorCode:
                EmailBinary.WriteUInt32(row, destination,
                    unchecked((uint)Convert.ToInt32(property.Value ?? 0, CultureInfo.InvariantCulture)));
                return null;
            case MapiPropertyType.Floating32:
                EmailBinary.WriteUInt32(row, destination, PstPropertyValueWriter.EncodeInline(property));
                return null;
            case MapiPropertyType.Boolean:
                row[destination] = Convert.ToBoolean(property.Value ?? false, CultureInfo.InvariantCulture) ? (byte)1 : (byte)0;
                return null;
            case MapiPropertyType.Integer64:
                EmailBinary.WriteUInt64(row, destination,
                    unchecked((ulong)Convert.ToInt64(property.Value ?? 0L, CultureInfo.InvariantCulture)));
                return null;
            case MapiPropertyType.Floating64:
            case MapiPropertyType.FloatingTime:
                EmailBinary.WriteUInt64(row, destination, unchecked((ulong)BitConverter.DoubleToInt64Bits(
                    OfficeIMO.Core.Internal.OfficeRoundTripText.ToDouble(property.Value ?? 0D, CultureInfo.InvariantCulture))));
                return null;
            case MapiPropertyType.Currency:
            case MapiPropertyType.Time:
                byte[] value = PstPropertyValueWriter.EncodeVariable(property, codePage);
                Buffer.BlockCopy(value, 0, row, destination, value.Length);
                return null;
            default:
                return PstPropertyValueWriter.EncodeVariable(property, codePage);
        }
    }
}
