using System.Buffers.Binary;

namespace OfficeIMO.Archives.Compression;

/// <summary>Incremental zero-seed XXH32 from the xxHash digest specification.</summary>
internal sealed class XxHash32 {
    private const uint Prime1 = 0x9E3779B1;
    private const uint Prime2 = 0x85EBCA77;
    private const uint Prime3 = 0xC2B2AE3D;
    private const uint Prime4 = 0x27D4EB2F;
    private const uint Prime5 = 0x165667B1;
    private const int StripeLength = 16;

    private readonly byte[] _tail = new byte[StripeLength];
    private long _length;
    private int _tailLength;
    private uint _lane1, _lane2, _lane3, _lane4;

    internal XxHash32() => Reset();

    internal void Reset() {
        _length = 0;
        _tailLength = 0;
        _lane1 = unchecked(Prime1 + Prime2);
        _lane2 = Prime2;
        _lane3 = 0;
        _lane4 = unchecked(0U - Prime1);
    }

    internal static uint Compute(ReadOnlySpan<byte> bytes) {
        var hash = new XxHash32();
        hash.Append(bytes);
        return hash.Finish();
    }

    internal void Append(ReadOnlySpan<byte> bytes) {
        _length += bytes.Length;
        if (_tailLength != 0) {
            int count = Math.Min(StripeLength - _tailLength, bytes.Length);
            bytes.Slice(0, count).CopyTo(_tail.AsSpan(_tailLength));
            _tailLength += count;
            if (_tailLength < StripeLength) return;
            Stripe(_tail);
            bytes = bytes.Slice(count);
        }

        while (bytes.Length >= StripeLength) {
            Stripe(bytes);
            bytes = bytes.Slice(StripeLength);
        }

        bytes.CopyTo(_tail);
        _tailLength = bytes.Length;
    }

    internal uint Finish() {
        unchecked {
            uint hash = _length < StripeLength ? Prime5
                : Rotate(_lane1, 1) + Rotate(_lane2, 7) + Rotate(_lane3, 12) + Rotate(_lane4, 18);
            hash += (uint)_length;
            int offset = 0;
            while (_tailLength - offset >= 4) {
                hash += BinaryPrimitives.ReadUInt32LittleEndian(_tail.AsSpan(offset)) * Prime3;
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

    private void Stripe(ReadOnlySpan<byte> bytes) {
        _lane1 = Round(_lane1, BinaryPrimitives.ReadUInt32LittleEndian(bytes));
        _lane2 = Round(_lane2, BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(4)));
        _lane3 = Round(_lane3, BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(8)));
        _lane4 = Round(_lane4, BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(12)));
    }

    private static uint Round(uint sum, uint lane) => unchecked(Rotate(sum + lane * Prime2, 13) * Prime1);
    private static uint Rotate(uint value, int count) => (value << count) | (value >> (32 - count));
}
