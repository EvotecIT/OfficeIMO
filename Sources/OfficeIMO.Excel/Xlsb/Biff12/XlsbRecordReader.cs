namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// Frames BIFF12 records without interpreting their record-specific payloads.
    /// </summary>
    internal static class XlsbRecordReader {
        internal const int DefaultMaxRecordBytes = 64 * 1024 * 1024;

        /// <summary>Reads all records from a BIFF12 part while enforcing a per-record allocation limit.</summary>
        internal static IReadOnlyList<XlsbRecord> ReadAll(
            Stream stream,
            int maxRecordBytes = DefaultMaxRecordBytes,
            XlsbRecordReadBudget? budget = null,
            System.Threading.CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(stream);
            if (!stream.CanRead) throw new ArgumentException("The BIFF12 stream must be readable.", nameof(stream));
            ArgumentOutOfRangeException.ThrowIfNegative(maxRecordBytes);

            var records = new List<XlsbRecord>();
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!TryRead(stream, maxRecordBytes, out XlsbRecord record)) break;
                budget?.Consume();
                records.Add(record);
            }

            return records.AsReadOnly();
        }

        /// <summary>Reads the next BIFF12 record, returning false only at a clean record boundary at end of stream.</summary>
        internal static bool TryRead(Stream stream, int maxRecordBytes, out XlsbRecord record) {
            ArgumentNullException.ThrowIfNull(stream);
            if (!stream.CanRead) throw new ArgumentException("The BIFF12 stream must be readable.", nameof(stream));
            ArgumentOutOfRangeException.ThrowIfNegative(maxRecordBytes);

            long offset = stream.CanSeek ? stream.Position : -1;
            int firstTypeByte = stream.ReadByte();
            if (firstTypeByte < 0) {
                record = null!;
                return false;
            }

            int headerSize = 1;
            int type = firstTypeByte & 0x7F;
            if ((firstTypeByte & 0x80) != 0) {
                int secondTypeByte = ReadRequiredByte(stream, "record type");
                headerSize++;
                type |= (secondTypeByte & 0x7F) << 7;
                if (type < 128) {
                    throw new InvalidDataException("The BIFF12 record type uses a non-canonical two-byte encoding.");
                }
            }

            int size = ReadVariableLengthValue(stream, ref headerSize);
            if (size > maxRecordBytes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxRecordBytes", maxRecordBytes, message: $"The BIFF12 record at offset {offset} declares {size} payload bytes, exceeding the configured limit of {maxRecordBytes} bytes.");
            }

            byte[] data = ReadPayload(stream, size, offset);
            record = new XlsbRecord(offset, headerSize, type, data);
            return true;
        }

        // A size is only a claim until its bytes are there, so a large one gets its memory as they arrive.
        private static byte[] ReadPayload(Stream stream, int size, long offset) {
            byte[] data = new byte[Math.Min(size, 1024 * 1024)];
            int filled = 0;
            while (true) {
                while (filled < data.Length) {
                    int read = stream.Read(data, filled, data.Length - filled);
                    if (read == 0) throw new EndOfStreamException($"The BIFF12 record at offset {offset} ended after {filled} of {size} payload bytes.");
                    filled += read;
                }
                if (filled == size) return data;
                Array.Resize(ref data, (int)Math.Min(size, 2L * filled));
            }
        }

        private static int ReadVariableLengthValue(Stream stream, ref int headerSize) {
            int value = 0;
            for (int index = 0; index < 4; index++) {
                int current = ReadRequiredByte(stream, "record size");
                headerSize++;
                value |= (current & 0x7F) << (index * 7);
                if ((current & 0x80) == 0 || index == 3) {
                    return value;
                }
            }

            throw new InvalidDataException("The BIFF12 record size header is invalid.");
        }

        private static int ReadRequiredByte(Stream stream, string fieldName) {
            int value = stream.ReadByte();
            if (value < 0) {
                throw new EndOfStreamException($"The BIFF12 stream ended inside the {fieldName} header.");
            }

            return value;
        }
    }
}
