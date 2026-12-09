using System.Buffers.Binary;
#if NET8_0_OR_GREATER
using System.Runtime.Intrinsics.X86;
using ArmCrc32 = System.Runtime.Intrinsics.Arm.Crc32;
#endif

namespace OfficeIMO.Archives.Compression;

/// <summary>CRC-32C (Castagnoli, RFC 3720): reflected polynomial 0x82F63B78, initial and final value all ones.</summary>
/// <remarks>Append data in any number of pieces; <see cref="GetCurrentHash"/> does not change the state. Processors with
/// a CRC-32C instruction (SSE4.2, ARMv8 CRC) use it; the table path gives the same result everywhere else.</remarks>
public sealed class Crc32C {
    private const uint Polynomial = 0x82F63B78U;
    private static readonly uint[] Table = CreateTable();
    private uint _register = uint.MaxValue;

    /// <summary>Adds <paramref name="data"/> to the checksum.</summary>
    /// <param name="data">The next bytes of the input.</param>
    public void Append(ReadOnlySpan<byte> data) => _register = Update(_register, data);

    /// <summary>Discards the appended data.</summary>
    public void Reset() => _register = uint.MaxValue;

    /// <summary>Returns the checksum of everything appended so far, without changing the state.</summary>
    /// <returns>The checksum.</returns>
    public uint GetCurrentHash() => ~_register;

    /// <summary>Computes the checksum of <paramref name="data"/>.</summary>
    /// <param name="data">The bytes to check.</param>
    /// <returns>The checksum.</returns>
    public static uint Hash(ReadOnlySpan<byte> data) => ~Update(uint.MaxValue, data);

    private static uint Update(uint crc, ReadOnlySpan<byte> data) {
        int index = 0;
#if NET8_0_OR_GREATER
        if (Sse42.X64.IsSupported) {
            ulong wide = crc;
            for (; index + 8 <= data.Length; index += 8) {
                wide = Sse42.X64.Crc32(wide, BinaryPrimitives.ReadUInt64LittleEndian(data.Slice(index)));
            }
            crc = (uint)wide;
            for (; index < data.Length; index++) crc = Sse42.Crc32(crc, data[index]);
            return crc;
        }
        if (ArmCrc32.Arm64.IsSupported) {
            for (; index + 8 <= data.Length; index += 8) {
                crc = ArmCrc32.Arm64.ComputeCrc32C(crc, BinaryPrimitives.ReadUInt64LittleEndian(data.Slice(index)));
            }
            for (; index < data.Length; index++) crc = ArmCrc32.ComputeCrc32C(crc, data[index]);
            return crc;
        }
#endif
        uint[] table = Table;
        for (; index + 8 <= data.Length; index += 8) {
            uint low = crc ^ BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(index));
            uint high = BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(index + 4));
            crc = table[1792 + (low & 0xFF)] ^ table[1536 + ((low >> 8) & 0xFF)] ^
                table[1280 + ((low >> 16) & 0xFF)] ^ table[1024 + (low >> 24)] ^
                table[768 + (high & 0xFF)] ^ table[512 + ((high >> 8) & 0xFF)] ^
                table[256 + ((high >> 16) & 0xFF)] ^ table[high >> 24];
        }
        for (; index < data.Length; index++) crc = table[(crc ^ data[index]) & 0xFF] ^ (crc >> 8);
        return crc;
    }

    // Table k holds each byte's remainder after k further zero bytes, so one 8-byte step is eight lookups.
    private static uint[] CreateTable() {
        var table = new uint[8 * 256];
        for (uint value = 0; value < 256; value++) {
            uint crc = value;
            for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? (crc >> 1) ^ Polynomial : crc >> 1;
            table[value] = crc;
        }
        for (int index = 256; index < table.Length; index++) {
            uint previous = table[index - 256];
            table[index] = (previous >> 8) ^ table[previous & 0xFF];
        }
        return table;
    }
}
