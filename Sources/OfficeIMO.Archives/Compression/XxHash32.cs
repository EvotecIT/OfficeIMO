using System.Buffers.Binary;
#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
#endif

namespace OfficeIMO.Archives.Compression;

/// <summary>XXH32 from the xxHash specification: the content and block checksums of LZ4 frames.</summary>
/// <remarks>Append data in any number of pieces; <see cref="GetCurrentHash"/> does not change the state, so the hash can
/// be read and appended to again.</remarks>
public sealed class XxHash32 {
    private const uint Prime1 = 0x9E3779B1;
    private const uint Prime2 = 0x85EBCA77;
    private const uint Prime3 = 0xC2B2AE3D;
    private const uint Prime4 = 0x27D4EB2F;
    private const uint Prime5 = 0x165667B1;
    private const int StripeLength = 16;

    private readonly byte[] _tail = new byte[StripeLength];
    private long _length;
    private int _tailLength;
    private readonly uint _seed;
    private uint _lane1, _lane2, _lane3, _lane4;

    /// <summary>Creates a hash with the given seed; LZ4 uses seed zero.</summary>
    /// <param name="seed">The XXH32 seed.</param>
    public XxHash32(uint seed = 0) {
        _seed = seed;
        Reset();
    }

    /// <summary>Discards the appended data and starts again with the same seed.</summary>
    public void Reset() {
        _length = 0;
        _tailLength = 0;
        _lane1 = unchecked(_seed + Prime1 + Prime2);
        _lane2 = unchecked(_seed + Prime2);
        _lane3 = _seed;
        _lane4 = unchecked(_seed - Prime1);
    }

    /// <summary>Computes XXH32 of <paramref name="data"/>.</summary>
    /// <param name="data">The bytes to hash.</param>
    /// <param name="seed">The XXH32 seed.</param>
    /// <returns>The hash.</returns>
    public static uint Hash(ReadOnlySpan<byte> data, uint seed = 0) {
        var hash = new XxHash32(seed);
        hash.Append(data);
        return hash.GetCurrentHash();
    }

    internal static uint Compute(byte[] bytes, int offset, int count) => Hash(new ReadOnlySpan<byte>(bytes, offset, count));

    internal void Append(byte[] bytes, int offset, int count) => Append(new ReadOnlySpan<byte>(bytes, offset, count));

    /// <summary>Adds <paramref name="data"/> to the hash.</summary>
    /// <param name="data">The next bytes of the input.</param>
    public void Append(ReadOnlySpan<byte> data) {
        int count = data.Length;
        _length += count;
        if (_tailLength != 0) {
            int take = Math.Min(StripeLength - _tailLength, count);
            data.Slice(0, take).CopyTo(_tail.AsSpan(_tailLength));
            _tailLength += take;
            if (_tailLength < StripeLength) return;
            Stripe(_tail, 0);
            data = data.Slice(take);
            count -= take;
        }

        if (count >= StripeLength) {
            // Lanes stay in registers across the run of whole stripes.
            uint lane1 = _lane1, lane2 = _lane2, lane3 = _lane3, lane4 = _lane4;
            int stripes = count / StripeLength;
#if NET8_0_OR_GREATER
            ref byte first = ref MemoryMarshal.GetReference(data);
            for (int index = 0; index < stripes; index++) {
                ref byte stripe = ref Unsafe.Add(ref first, index * StripeLength);
                lane1 = Round(lane1, Little(Unsafe.ReadUnaligned<uint>(ref stripe)));
                lane2 = Round(lane2, Little(Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref stripe, 4))));
                lane3 = Round(lane3, Little(Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref stripe, 8))));
                lane4 = Round(lane4, Little(Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref stripe, 12))));
            }
#else
            for (int index = 0; index < stripes; index++) {
                ReadOnlySpan<byte> stripe = data.Slice(index * StripeLength, StripeLength);
                lane1 = Round(lane1, BinaryPrimitives.ReadUInt32LittleEndian(stripe));
                lane2 = Round(lane2, BinaryPrimitives.ReadUInt32LittleEndian(stripe.Slice(4)));
                lane3 = Round(lane3, BinaryPrimitives.ReadUInt32LittleEndian(stripe.Slice(8)));
                lane4 = Round(lane4, BinaryPrimitives.ReadUInt32LittleEndian(stripe.Slice(12)));
            }
#endif
            _lane1 = lane1; _lane2 = lane2; _lane3 = lane3; _lane4 = lane4;
            data = data.Slice(stripes * StripeLength);
            count -= stripes * StripeLength;
        }

        data.CopyTo(_tail);
        _tailLength = count;
    }

    /// <summary>Returns the hash of everything appended so far, without changing the state.</summary>
    /// <returns>The hash.</returns>
    public uint GetCurrentHash() {
        unchecked {
            uint hash = _length < StripeLength ? _seed + Prime5
                : Rotate(_lane1, 1) + Rotate(_lane2, 7) + Rotate(_lane3, 12) + Rotate(_lane4, 18);
            hash += (uint)_length;
            int offset = 0;
            while (_tailLength - offset >= 4) {
                hash += ArchiveLittleEndian.Read32(_tail, offset) * Prime3;
                hash = Rotate(hash, 17) * Prime4;
                offset += 4;
            }
            for (; offset < _tailLength; offset++) {
                hash += _tail[offset] * Prime5;
                hash = Rotate(hash, 11) * Prime1;
            }
            hash = (hash ^ (hash >> 15)) * Prime2;
            hash = (hash ^ (hash >> 13)) * Prime3;
            return hash ^ (hash >> 16);
        }
    }

    private void Stripe(byte[] bytes, int offset) {
        _lane1 = Round(_lane1, ArchiveLittleEndian.Read32(bytes, offset));
        _lane2 = Round(_lane2, ArchiveLittleEndian.Read32(bytes, offset + 4));
        _lane3 = Round(_lane3, ArchiveLittleEndian.Read32(bytes, offset + 8));
        _lane4 = Round(_lane4, ArchiveLittleEndian.Read32(bytes, offset + 12));
    }

    private static uint Round(uint sum, uint lane) => unchecked(Rotate(sum + lane * Prime2, 13) * Prime1);
#if NET8_0_OR_GREATER
    private static uint Little(uint value) => BitConverter.IsLittleEndian ? value : BinaryPrimitives.ReverseEndianness(value);
    private static uint Rotate(uint value, int count) => System.Numerics.BitOperations.RotateLeft(value, count);
#else
    private static uint Rotate(uint value, int count) => (value << count) | (value >> (32 - count));
#endif
}
