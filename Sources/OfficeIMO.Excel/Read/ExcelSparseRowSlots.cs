using System.Runtime.InteropServices;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Finds the filled slots of a row that spans many columns. A sheet can declare all 16,384 columns and fill a few of
    /// them, so readers of such rows visit the filled slots and leave the storage of the others alone.
    /// </summary>
    internal static class ExcelSparseRowSlots {
        /// <summary>Rows with fewer columns are cheaper to process slot by slot.</summary>
        internal const int MinimumFields = 256;

        /// <summary>Returns the first nonzero slot at or after <paramref name="start"/>, or -1.</summary>
        internal static int NextFilled(ReadOnlySpan<byte> slots, int start) {
            if (start >= slots.Length) return -1;
            if (slots[start] != 0) return start;
#if NET8_0_OR_GREATER
            int offset = slots.Slice(start).IndexOfAnyExcept((byte)0);
            return offset < 0 ? -1 : start + offset;
#else
            while (start <= slots.Length - sizeof(ulong) && MemoryMarshal.Read<ulong>(slots.Slice(start)) == 0) start += sizeof(ulong);
            while (start < slots.Length) {
                if (slots[start] != 0) return start;
                start++;
            }
            return -1;
#endif
        }
    }
}
