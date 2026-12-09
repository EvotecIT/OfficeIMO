using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Compression;

/// <summary>CRC-32 with the reflected polynomial 0xEDB88320, initial and final value all ones (CRC-32/ISO-HDLC): the
/// check of ZIP members, gzip members, lzip members, 7z streams, xz blocks and PNG chunks.</summary>
/// <remarks>Append data in any number of pieces; <see cref="GetCurrentHash"/> does not change the state.</remarks>
public sealed class Crc32 {
    private uint _register = OfficeCrc32.Begin();

    /// <summary>Adds <paramref name="data"/> to the checksum.</summary>
    /// <param name="data">The next bytes of the input.</param>
    public void Append(ReadOnlySpan<byte> data) => _register = Update(_register, data);

    /// <summary>Discards the appended data.</summary>
    public void Reset() => _register = OfficeCrc32.Begin();

    /// <summary>Returns the checksum of everything appended so far, without changing the state.</summary>
    /// <returns>The checksum.</returns>
    public uint GetCurrentHash() => OfficeCrc32.Complete(_register);

    /// <summary>Computes the checksum of <paramref name="data"/>.</summary>
    /// <param name="data">The bytes to check.</param>
    /// <returns>The checksum.</returns>
    public static uint Hash(ReadOnlySpan<byte> data) => OfficeCrc32.Complete(Update(OfficeCrc32.Begin(), data));

    private static uint Update(uint state, ReadOnlySpan<byte> data) {
#if NET8_0_OR_GREATER
        return OfficeCrc32.Append(state, data);
#else
        byte[] buffer = System.Buffers.ArrayPool<byte>.Shared.Rent(Math.Min(data.Length, 64 * 1024));
        try {
            while (!data.IsEmpty) {
                int count = Math.Min(buffer.Length, data.Length);
                data.Slice(0, count).CopyTo(buffer);
                state = OfficeCrc32.Append(state, buffer, 0, count);
                data = data.Slice(count);
            }
            return state;
        } finally {
            System.Buffers.ArrayPool<byte>.Shared.Return(buffer);
        }
#endif
    }
}
