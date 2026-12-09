using System.Buffers.Binary;

namespace OfficeIMO.Archives.Compression;

/// <summary>XXH64 from the xxHash specification: the content checksum of Zstandard frames.</summary>
/// <remarks>Append data in any number of pieces; <see cref="GetCurrentHash"/> does not change the state, so the hash can
/// be read and appended to again.</remarks>
public sealed class XxHash64 {
    private const ulong Prime1 = 11400714785074694791UL;
    private const ulong Prime2 = 14029467366897019727UL;
    private const ulong Prime3 = 1609587929392839161UL;
    private const ulong Prime4 = 9650029242287828579UL;
    private const ulong Prime5 = 2870177450012600261UL;

    private readonly ulong _seed;
    private readonly byte[] _pending = new byte[32];
    private ulong _v1, _v2, _v3, _v4;
    private int _pendingLength;
    private ulong _length;

    /// <summary>Creates a hash with the given seed; Zstandard uses seed zero.</summary>
    /// <param name="seed">The XXH64 seed.</param>
    public XxHash64(ulong seed = 0) {
        _seed = seed;
        Reset();
    }

    /// <summary>Discards the appended data and starts again with the same seed.</summary>
    public void Reset() {
        _v1 = unchecked(_seed + Prime1 + Prime2);
        _v2 = unchecked(_seed + Prime2);
        _v3 = _seed;
        _v4 = unchecked(_seed - Prime1);
        _pendingLength = 0;
        _length = 0;
    }

    /// <summary>Computes XXH64 of <paramref name="data"/>.</summary>
    /// <param name="data">The bytes to hash.</param>
    /// <param name="seed">The XXH64 seed.</param>
    /// <returns>The hash.</returns>
    public static ulong Hash(ReadOnlySpan<byte> data, ulong seed = 0) {
        var hash = new XxHash64(seed);
        hash.Append(data);
        return hash.GetCurrentHash();
    }

    internal static ulong Compute(byte[] data, int offset, int count, ulong seed = 0) =>
        Hash(new ReadOnlySpan<byte>(data, offset, count), seed);

    internal void Append(byte[] data, int offset, int count) => Append(new ReadOnlySpan<byte>(data, offset, count));

    /// <summary>Adds <paramref name="data"/> to the hash.</summary>
    /// <param name="data">The next bytes of the input.</param>
    public void Append(ReadOnlySpan<byte> data) {
        _length += (ulong)data.Length;
        if (_pendingLength > 0) {
            int take = Math.Min(32 - _pendingLength, data.Length);
            data.Slice(0, take).CopyTo(_pending.AsSpan(_pendingLength));
            _pendingLength += take;
            data = data.Slice(take);
            if (_pendingLength < 32) return;
            Stripe(_pending);
            _pendingLength = 0;
        }
        while (data.Length >= 32) {
            Stripe(data);
            data = data.Slice(32);
        }
        if (!data.IsEmpty) {
            data.CopyTo(_pending);
            _pendingLength = data.Length;
        }
    }

    internal ulong Complete() => GetCurrentHash();

    /// <summary>Returns the hash of everything appended so far, without changing the state.</summary>
    /// <returns>The hash.</returns>
    public ulong GetCurrentHash() {
        ulong hash;
        unchecked {
            if (_length >= 32) {
                hash = RotateLeft(_v1, 1) + RotateLeft(_v2, 7) + RotateLeft(_v3, 12) + RotateLeft(_v4, 18);
                hash = Merge(hash, _v1);
                hash = Merge(hash, _v2);
                hash = Merge(hash, _v3);
                hash = Merge(hash, _v4);
            } else {
                hash = _seed + Prime5;
            }
            hash += _length;
            int index = 0;
            for (; index + 8 <= _pendingLength; index += 8) {
                hash ^= Round(0, Read64(_pending, index));
                hash = RotateLeft(hash, 27) * Prime1 + Prime4;
            }
            if (index + 4 <= _pendingLength) {
                hash ^= Read32(_pending, index) * Prime1;
                hash = RotateLeft(hash, 23) * Prime2 + Prime3;
                index += 4;
            }
            for (; index < _pendingLength; index++) {
                hash ^= _pending[index] * Prime5;
                hash = RotateLeft(hash, 11) * Prime1;
            }
            hash ^= hash >> 33;
            hash *= Prime2;
            hash ^= hash >> 29;
            hash *= Prime3;
            hash ^= hash >> 32;
        }
        return hash;
    }

    private void Stripe(ReadOnlySpan<byte> data) {
        _v1 = Round(_v1, BinaryPrimitives.ReadUInt64LittleEndian(data));
        _v2 = Round(_v2, BinaryPrimitives.ReadUInt64LittleEndian(data.Slice(8)));
        _v3 = Round(_v3, BinaryPrimitives.ReadUInt64LittleEndian(data.Slice(16)));
        _v4 = Round(_v4, BinaryPrimitives.ReadUInt64LittleEndian(data.Slice(24)));
    }

    private static ulong Round(ulong accumulator, ulong lane) =>
        unchecked(RotateLeft(accumulator + lane * Prime2, 31) * Prime1);

    private static ulong Merge(ulong hash, ulong accumulator) =>
        unchecked((hash ^ Round(0, accumulator)) * Prime1 + Prime4);

    private static ulong RotateLeft(ulong value, int count) => (value << count) | (value >> (64 - count));

    private static ulong Read64(byte[] data, int offset) =>
        Read32(data, offset) | Read32(data, offset + 4) << 32;

    private static ulong Read32(byte[] data, int offset) =>
        (uint)(data[offset] | data[offset + 1] << 8 | data[offset + 2] << 16 | data[offset + 3] << 24);
}
