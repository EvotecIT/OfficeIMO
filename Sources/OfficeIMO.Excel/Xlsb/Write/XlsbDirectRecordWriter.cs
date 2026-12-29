using OfficeIMO.Excel.LegacyXls.Biff;
using System.Buffers;
using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Writes the dense direct-tabular BIFF12 lane through one reusable buffer.
    /// This avoids issuing a separate virtual stream call for every primitive byte.
    /// </summary>
    internal sealed class XlsbDirectRecordWriter : IDisposable {
        private const int BrtCellRk = 2;
        private const int BrtCellReal = 5;
        private const int BrtCellError = 3;
        private const byte NumErrorCode = 0x24; // #NUM!
        private const int BufferSize = 32 * 1024;

        private readonly Stream _stream;
        private byte[]? _buffer;
        private int _position;

        internal XlsbDirectRecordWriter(Stream stream) {
            _stream = stream ?? throw new ArgumentNullException(nameof(stream));
            if (!stream.CanWrite) throw new ArgumentException("The BIFF12 destination must be writable.", nameof(stream));
            _buffer = ArrayPool<byte>.Shared.Rent(BufferSize);
        }

        internal void WriteRecord(int recordType) => WriteHeader(recordType, payloadLength: 0);

        internal void WriteHeader(int recordType, int payloadLength) {
            byte[] buffer = EnsureAvailable(6);
            _position += XlsbRecordWriter.EncodeHeader(recordType, payloadLength, buffer, _position);
        }

        internal void WriteRowHeader(int recordType, int zeroBasedRow, int columnCount, byte[] defaultRowProperties) {
            int spanCount = checked((columnCount + 1023) / 1024);
            int payloadLength = checked(17 + spanCount * 8);
            byte[] buffer = EnsureAvailable(checked(6 + payloadLength));
            int offset = _position;
            offset += XlsbRecordWriter.EncodeHeader(recordType, payloadLength, buffer, offset);
            offset = AppendUInt32(buffer, offset, checked((uint)zeroBasedRow));
            Buffer.BlockCopy(defaultRowProperties, 0, buffer, offset, defaultRowProperties.Length);
            offset += defaultRowProperties.Length;
            offset = AppendUInt32(buffer, offset, checked((uint)spanCount));
            for (int span = 0; span < spanCount; span++) {
                uint first = checked((uint)(span * 1024));
                uint last = checked((uint)Math.Min(columnCount - 1, ((span + 1) * 1024) - 1));
                offset = AppendUInt32(buffer, offset, first);
                offset = AppendUInt32(buffer, offset, last);
            }
            _position = offset;
        }

        internal void WriteTextCell(int recordType, int zeroBasedColumn, string value) {
            int payloadLength = checked(12 + value.Length * 2);
            byte[] buffer = GetBuffer();
            int maximumRecordLength = checked(6 + payloadLength);
            if (maximumRecordLength > buffer.Length) {
                Flush();
                int headerLength = XlsbRecordWriter.EncodeHeader(recordType, payloadLength, buffer);
                _stream.Write(buffer, 0, headerLength);
                WriteUInt32(checked((uint)zeroBasedColumn));
                WriteUInt32(0U);
                WriteWideString(value);
                return;
            }

            buffer = EnsureAvailable(maximumRecordLength);
            int offset = _position;
            offset += XlsbRecordWriter.EncodeHeader(recordType, payloadLength, buffer, offset);
            offset = AppendUInt32(buffer, offset, checked((uint)zeroBasedColumn));
            offset = AppendUInt32(buffer, offset, 0U);
            offset = AppendUInt32(buffer, offset, checked((uint)value.Length));
            _position = AppendWideCharacters(buffer, offset, value, 0, value.Length);
        }

        internal void WriteSharedStringCell(int recordType, int zeroBasedColumn, int index) {
            byte[] buffer = EnsureAvailable(18);
            int offset = _position;
            offset += XlsbRecordWriter.EncodeHeader(recordType, payloadLength: 12, buffer, offset);
            offset = AppendUInt32(buffer, offset, checked((uint)zeroBasedColumn));
            offset = AppendUInt32(buffer, offset, 0U);
            offset = AppendUInt32(buffer, offset, checked((uint)index));
            _position = offset;
        }

        internal void WriteNumberCell(int recordType, int zeroBasedColumn, double value, uint styleIndex = 0U) {
            byte[] buffer = EnsureAvailable(22);
            int offset = _position;
            if (recordType == BrtCellReal && (double.IsNaN(value) || double.IsInfinity(value))) {
                // BIFF12 has no NaN or infinite number; Excel shows #NUM! for such a result.
                offset += XlsbRecordWriter.EncodeHeader(BrtCellError, payloadLength: 9, buffer, offset);
                offset = AppendUInt32(buffer, offset, checked((uint)zeroBasedColumn));
                offset = AppendUInt32(buffer, offset, styleIndex);
                buffer[offset++] = NumErrorCode;
                _position = offset;
                return;
            }
            // A plain number that has an exact RK form uses the 4-byte BrtCellRk payload, as Excel does.
            if (recordType == BrtCellReal && BiffRkNumberReader.TryEncodeRkNumber(value, out uint rk)) {
                offset += XlsbRecordWriter.EncodeHeader(BrtCellRk, payloadLength: 12, buffer, offset);
                offset = AppendUInt32(buffer, offset, checked((uint)zeroBasedColumn));
                offset = AppendUInt32(buffer, offset, styleIndex);
                _position = AppendUInt32(buffer, offset, rk);
                return;
            }
            offset += XlsbRecordWriter.EncodeHeader(recordType, payloadLength: 16, buffer, offset);
            offset = AppendUInt32(buffer, offset, checked((uint)zeroBasedColumn));
            offset = AppendUInt32(buffer, offset, styleIndex);
            ulong bits = unchecked((ulong)BitConverter.DoubleToInt64Bits(value));
            offset = AppendUInt64(buffer, offset, bits);
            _position = offset;
        }

        internal void WriteBooleanCell(int recordType, int zeroBasedColumn, bool value) {
            byte[] buffer = EnsureAvailable(15);
            int offset = _position;
            offset += XlsbRecordWriter.EncodeHeader(recordType, payloadLength: 9, buffer, offset);
            offset = AppendUInt32(buffer, offset, checked((uint)zeroBasedColumn));
            offset = AppendUInt32(buffer, offset, 0U);
            buffer[offset++] = value ? (byte)1 : (byte)0;
            _position = offset;
        }

        internal void WriteUInt32(uint value) {
            byte[] buffer = EnsureAvailable(sizeof(uint));
            _position = AppendUInt32(buffer, _position, value);
        }

        internal void WriteByte(byte value) {
            byte[] buffer = EnsureAvailable(1);
            buffer[_position++] = value;
        }

        internal void WriteBytes(byte[] value) {
            for (int offset = 0; offset < value.Length;) {
                int count = Math.Min(GetBuffer().Length, value.Length - offset);
                Buffer.BlockCopy(value, offset, EnsureAvailable(count), _position, count);
                _position += count;
                offset += count;
            }
        }

        internal void WriteWideString(string value) {
            ArgumentNullException.ThrowIfNull(value);
            WriteUInt32(checked((uint)value.Length));

            byte[] buffer = GetBuffer();
            int charsPerChunk = buffer.Length / 2;
            for (int offset = 0; offset < value.Length; offset += charsPerChunk) {
                int characterCount = Math.Min(charsPerChunk, value.Length - offset);
                int byteCount = checked(characterCount * 2);
                buffer = EnsureAvailable(byteCount);
                _position = AppendWideCharacters(buffer, _position, value, offset, characterCount);
            }
        }

        public void Dispose() {
            byte[]? buffer = _buffer;
            _buffer = null;
            if (buffer != null) {
                try {
                    if (_position != 0) _stream.Write(buffer, 0, _position);
                } finally {
                    _position = 0;
                    ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
                }
            }
        }

        private byte[] EnsureAvailable(int count) {
            byte[] buffer = GetBuffer();
            if (count > buffer.Length) {
                throw new ArgumentOutOfRangeException(nameof(count), "The BIFF12 direct-write chunk exceeds its buffer.");
            }
            if (buffer.Length - _position < count) Flush();
            return buffer;
        }

        internal void Flush() {
            if (_position == 0) return;
            try {
                _stream.Write(GetBuffer(), 0, _position);
            } finally {
                // A destination may accept a prefix before failing. Disposal must
                // never replay that pending record or replace its write exception.
                _position = 0;
            }
        }

        private byte[] GetBuffer() =>
            _buffer ?? throw new ObjectDisposedException(nameof(XlsbDirectRecordWriter));

        /// <summary>Copies UTF16 code units verbatim, including isolated surrogates, in BIFF12 byte order.</summary>
        private static int AppendWideCharacters(byte[] buffer, int offset, string value, int sourceOffset, int characterCount) {
#if NET8_0_OR_GREATER
            if (BitConverter.IsLittleEndian) {
                System.Runtime.InteropServices.MemoryMarshal.AsBytes(value.AsSpan(sourceOffset, characterCount))
                    .CopyTo(buffer.AsSpan(offset, checked(characterCount * 2)));
                return offset + characterCount * 2;
            }
#endif
            for (int index = 0; index < characterCount; index++) {
                ushort character = value[sourceOffset + index];
                buffer[offset++] = (byte)character;
                buffer[offset++] = (byte)(character >> 8);
            }
            return offset;
        }

        private static int AppendUInt32(byte[] buffer, int offset, uint value) {
#if NET8_0_OR_GREATER
            System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(buffer.AsSpan(offset, sizeof(uint)), value);
            return offset + sizeof(uint);
#else
            buffer[offset++] = (byte)value;
            buffer[offset++] = (byte)(value >> 8);
            buffer[offset++] = (byte)(value >> 16);
            buffer[offset++] = (byte)(value >> 24);
            return offset;
#endif
        }

        private static int AppendUInt64(byte[] buffer, int offset, ulong value) {
#if NET8_0_OR_GREATER
            System.Buffers.Binary.BinaryPrimitives.WriteUInt64LittleEndian(buffer.AsSpan(offset, sizeof(ulong)), value);
            return offset + sizeof(ulong);
#else
            offset = AppendUInt32(buffer, offset, unchecked((uint)value));
            return AppendUInt32(buffer, offset, unchecked((uint)(value >> 32)));
#endif
        }
    }
}
