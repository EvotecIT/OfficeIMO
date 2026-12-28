using System.Buffers;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeDeflateStreamValidator {
        private static int[] RentHeaderArray(int length, DeflateWorkspace? workspace) =>
            workspace == null ? new int[length] : workspace.RentCleared(length);

        // Rented arrays can be longer than requested and hold earlier content, so users keep their own length.
        private static byte[] RentBytes(int length) =>
            ArrayPool<byte>.Shared.Rent(length);

        // Cleared, because decoded content can come from an encrypted archive.
        private static void ReturnBytes(byte[] buffer) {
            ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        }

        /// <summary>Owns only integer Huffman metadata until its block has been fully decoded.</summary>
        /// <remarks>One idle workspace is kept with its arrays: an archive of small files needs one per file, and taking each
        /// array from the shared pool cost more than decoding such a file.</remarks>
        private sealed class DeflateWorkspace : IDisposable {
            private static DeflateWorkspace? s_idle;
            private readonly int[]?[] _arrays = new int[24][];
            private int _count;

            private DeflateWorkspace() { }

            internal static DeflateWorkspace Rent() => Interlocked.Exchange(ref s_idle, null) ?? new DeflateWorkspace();

            internal int[] RentCleared(int length) {
                if (_count == _arrays.Length) throw new InvalidOperationException("The Huffman workspace is full.");
                int[]? buffer = _arrays[_count];
                if (buffer == null || buffer.Length < length) {
                    // Rounded up, so that slightly larger tables of a later block fit too.
                    int capacity = 16;
                    while (capacity < length) capacity <<= 1;
                    _arrays[_count] = buffer = new int[capacity];
                } else {
                    Array.Clear(buffer, 0, length);
                }
                _count++;
                return buffer;
            }

            internal void Reset() => _count = 0;

            // Every table is cleared when it is rented, so the tables are kept as they are. No one may use the workspace afterwards.
            public void Dispose() {
                _count = 0;
                Volatile.Write(ref s_idle, this);
            }
        }
    }
}
