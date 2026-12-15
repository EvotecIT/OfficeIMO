using System.Runtime.InteropServices;

namespace OfficeIMO.Email;

internal static class EmailBytes {
    // A memory block that covers a whole array is used as is; a slice is copied once.
    internal static byte[] AsArray(ReadOnlyMemory<byte> bytes) =>
        MemoryMarshal.TryGetArray(bytes, out ArraySegment<byte> segment) && segment.Array != null &&
        segment.Offset == 0 && segment.Count == segment.Array.Length ? segment.Array : bytes.ToArray();
}
