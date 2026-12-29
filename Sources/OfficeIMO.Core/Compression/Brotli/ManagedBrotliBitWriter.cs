using System.Buffers.Binary;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Compression;

/// <summary>Collects a stream's bits in memory. The caller makes room before it writes and drains the whole bytes.</summary>
internal sealed class ManagedBrotliBitWriter {
    private readonly Stream _destination;
    private byte[] _buffer = new byte[256];
    private int _length;
    private ulong _bits;
    private int _count;

    internal ManagedBrotliBitWriter(Stream destination) => _destination = destination;

    /// <summary>How many bits the last byte still has room for.</summary>
    internal int Padding => -_count & 7;

    /// <summary>Makes room for this many bits, and for the whole words that are stored to write them.</summary>
    internal void Reserve(long bits) {
        int needed = checked(_length + (int)(bits >> 3) + 32);
        if (_buffer.Length < needed) Array.Resize(ref _buffer, Math.Max(needed, 2 * _buffer.Length));
    }

    internal void Write(int value, int count) {
        Cursor cursor = Begin();
        cursor.Add((uint)value, count);
        cursor.Store();
        Resume(cursor);
    }

    /// <summary>The place to write at. Keep it in a local and give it back to <see cref="Resume"/>.</summary>
    internal Cursor Begin() => new(_buffer, _length, _bits, _count);

    internal void Resume(in Cursor cursor) => (_length, _bits, _count) = (cursor.Length, cursor.Bits, cursor.Count);

    internal void Align() => Write(0, Padding);

    internal void WriteAligned(byte[] bytes, int start, int count) {
        Drain();
        _destination.Write(bytes, start, count);
    }

    /// <summary>Writes the whole bytes to the destination.</summary>
    internal void Drain() {
        if (_length != 0) _destination.Write(_buffer, 0, _length);
        _length = 0;
    }

    /// <summary>Writes bits inside the room that the caller reserved.</summary>
    internal struct Cursor {
        private readonly byte[] _buffer;

        internal Cursor(byte[] buffer, int length, ulong bits, int count) {
            _buffer = buffer;
            Length = length;
            Bits = bits;
            Count = count;
        }

        internal int Length { get; private set; }
        internal ulong Bits { get; private set; }
        internal int Count { get; private set; }

        /// <summary>Adds bits without storing them. At most 57 fit between two calls of <see cref="Store"/>.</summary>
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        internal void Add(uint value, int count) {
            Bits |= (ulong)value << Count;
            Count += count;
        }

        /// <summary>Adds a code that has its length in the upper half.</summary>
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        internal void AddCode(int code) => Add((ushort)code, code >> 16);

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        internal void Store() {
            BinaryPrimitives.WriteUInt64LittleEndian(new Span<byte>(_buffer, Length, sizeof(ulong)), Bits);
            Length += Count >> 3;
            Bits >>= Count & ~7;
            Count &= 7;
        }
    }
}
