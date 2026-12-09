using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Compression;

/// <summary>Adler-32 from RFC 1950: the check of zlib streams.</summary>
/// <remarks>Append data in any number of pieces; <see cref="GetCurrentHash"/> does not change the state.</remarks>
public sealed class Adler32 {
    private uint _state = OfficeAdler32.Begin();

    /// <summary>Adds <paramref name="data"/> to the checksum.</summary>
    /// <param name="data">The next bytes of the input.</param>
    public void Append(ReadOnlySpan<byte> data) => _state = Update(_state, data);

    /// <summary>Discards the appended data.</summary>
    public void Reset() => _state = OfficeAdler32.Begin();

    /// <summary>Returns the checksum of everything appended so far, without changing the state.</summary>
    /// <returns>The checksum.</returns>
    public uint GetCurrentHash() => _state;

    /// <summary>Computes the checksum of <paramref name="data"/>.</summary>
    /// <param name="data">The bytes to check.</param>
    /// <returns>The checksum.</returns>
    public static uint Hash(ReadOnlySpan<byte> data) => Update(OfficeAdler32.Begin(), data);

    private static uint Update(uint state, ReadOnlySpan<byte> data) {
#if NET8_0_OR_GREATER
        return OfficeAdler32.Append(state, data);
#else
        byte[] buffer = System.Buffers.ArrayPool<byte>.Shared.Rent(Math.Min(data.Length, 64 * 1024));
        try {
            while (!data.IsEmpty) {
                int count = Math.Min(buffer.Length, data.Length);
                data.Slice(0, count).CopyTo(buffer);
                state = OfficeAdler32.Append(state, buffer, 0, count);
                data = data.Slice(count);
            }
            return state;
        } finally {
            System.Buffers.ArrayPool<byte>.Shared.Return(buffer);
        }
#endif
    }
}
