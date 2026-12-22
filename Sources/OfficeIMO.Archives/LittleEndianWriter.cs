namespace OfficeIMO.Archives;

/// <summary>Little-endian record builder for archive headers. <see cref="Clear"/> starts the next record in the same buffer.</summary>
internal sealed class LittleEndianWriter {
    private byte[] _buffer = new byte[128];
    private int _count;

    internal long Length => _count;

    internal LittleEndianWriter Clear() {
        _count = 0;
        return this;
    }

    internal LittleEndianWriter UInt16(ushort value) {
        Reserve(sizeof(ushort));
        _buffer[_count++] = (byte)value;
        _buffer[_count++] = (byte)(value >> 8);
        return this;
    }

    internal LittleEndianWriter UInt32(uint value) => UInt16((ushort)value).UInt16((ushort)(value >> 16));

    internal LittleEndianWriter UInt64(ulong value) => UInt32((uint)value).UInt32((uint)(value >> 32));

    internal LittleEndianWriter Bytes(byte[] value) {
        Reserve(value.Length);
        Buffer.BlockCopy(value, 0, _buffer, _count, value.Length);
        _count += value.Length;
        return this;
    }

    internal void WriteTo(Stream destination) => destination.Write(_buffer, 0, _count);

    private void Reserve(int count) {
        if (count > _buffer.Length - _count) Array.Resize(ref _buffer, Math.Max(checked(_count + count), _buffer.Length * 2));
    }
}
