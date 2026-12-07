using System.Buffers;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Shares the boxes of repeated whole numbers and dates within one worksheet read, so a column of recurring
    /// values (days, quantities, codes, flags) does not allocate a new box for every cell.
    /// </summary>
    /// <remarks>
    /// Each value maps to one slot, which holds the last box written to it and is replaced on a miss. A box is
    /// reused only when its type and bits match exactly, so a shared box reads, formats and compares exactly as a
    /// fresh one would (negative zero and DateTime kinds stay distinct). The slot arrays are pooled and cleared on
    /// release. Concurrent use can only miss: a slot holds a complete reference and every hit is checked.
    /// </remarks>
    internal sealed class ExcelValueBoxCache {
        // Whole numbers index by value, so a run of consecutive integers (ids, quantities) never collides.
        private const int NumberSlots = 8192;
        // Dates index by day number, so any eleven years of whole days fit without a collision.
        private const int DateSlots = 4096;
        private const double LargestIndexedNumber = int.MaxValue;

        private object?[]? _numbers;
        private object?[]? _dates;

        /// <summary>Returns a boxed <paramref name="value"/>, shared with earlier cells that held the same whole number.</summary>
        internal object Box(double value) {
            // Fractions rarely repeat in a way a single slot can keep, so they box as before.
            if (!(value >= -LargestIndexedNumber && value <= LargestIndexedNumber)) return value;
            int whole = (int)value;
            if (whole != value) return value;

            object?[] slots = _numbers ??= Rent(NumberSlots);
            ref object? slot = ref slots[whole & (NumberSlots - 1)];
            object? cached = slot;
            if (cached is double existing
                && BitConverter.DoubleToInt64Bits(existing) == BitConverter.DoubleToInt64Bits(value)) {
                return cached;
            }

            object boxed = value;
            slot = boxed;
            return boxed;
        }

        /// <summary>Returns a boxed <paramref name="value"/>, shared with earlier cells that held the same date and time.</summary>
        internal object Box(DateTime value) {
            // Two local times in a repeated daylight-saving hour share ticks but not the instant, so local values are not shared.
            if (value.Kind == DateTimeKind.Local) return value;
            long ticks = value.Ticks;
            long day = ticks / TimeSpan.TicksPerDay;
            long time = ticks - day * TimeSpan.TicksPerDay;
            int index = (int)(day ^ (time * 0x9E3779B1L >> 20)) & (DateSlots - 1);

            object?[] slots = _dates ??= Rent(DateSlots);
            ref object? slot = ref slots[index];
            object? cached = slot;
            if (cached is DateTime existing && existing.Ticks == ticks && existing.Kind == value.Kind) {
                return cached;
            }

            object boxed = value;
            slot = boxed;
            return boxed;
        }

        /// <summary>Returns the slot arrays to the pool; the boxes already handed out stay valid.</summary>
        internal void Release() {
            Return(ref _numbers);
            Return(ref _dates);
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static object?[] Rent(int length) => ArrayPool<object?>.Shared.Rent(length);

        private static void Return(ref object?[]? slots) {
            if (slots == null) return;
            ArrayPool<object?>.Shared.Return(slots, clearArray: true);
            slots = null;
        }
    }
}
