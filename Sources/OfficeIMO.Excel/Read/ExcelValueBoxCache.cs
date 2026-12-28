using System.Buffers;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Shares the boxes of repeated numbers and dates within one worksheet read, so a column of recurring
    /// values (days, quantities, prices, codes, flags) does not allocate a new box for every cell.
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
        private const int FractionSlots = 2048;
        private const double LargestIndexedNumber = int.MaxValue;
        // Measurements rarely repeat while prices and rates do, so a read stops looking once misses use up this
        // allowance; every hit earns some back.
        private const int FractionMissAllowance = 256;
        private const int FractionHitCredit = 8;

        private object?[]? _numbers;
        private object?[]? _fractions;
        private object?[]? _dates;
        private int _fractionAllowance = FractionMissAllowance;

        /// <summary>Returns a boxed <paramref name="value"/>, shared with earlier cells that held the same number.</summary>
        internal object Box(double value) {
            bool isWhole = TryGetWhole(value, out int whole);
            if (!isWhole && _fractionAllowance <= 0) return value;
            ref object? slot = ref GetNumberSlot(value, isWhole, whole);
            object? cached = slot;
            if (cached is double existing
                && BitConverter.DoubleToInt64Bits(existing) == BitConverter.DoubleToInt64Bits(value)) {
                if (!isWhole) CreditFractionHit();
                return cached;
            }

            if (!isWhole) _fractionAllowance--;
            object boxed = value;
            slot = boxed;
            return boxed;
        }

        private static bool TryGetWhole(double value, out int whole) {
            whole = 0;
            if (!(value >= -LargestIndexedNumber && value <= LargestIndexedNumber)) return false;
            whole = (int)value;
            return whole == value;
        }

        private ref object? GetNumberSlot(double value, bool isWhole, int whole) {
            if (isWhole) return ref (_numbers ??= Rent(NumberSlots))[whole & (NumberSlots - 1)];
            // Nearby fractions differ in the low bits, so the multiplication spreads them over the slots.
            ulong hash = (ulong)BitConverter.DoubleToInt64Bits(value) * 0x9E3779B97F4A7C15UL;
            return ref (_fractions ??= Rent(FractionSlots))[(int)(hash >> 32) & (FractionSlots - 1)];
        }

        private void CreditFractionHit() =>
            _fractionAllowance = Math.Min(FractionMissAllowance, _fractionAllowance + FractionHitCredit);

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
            Return(ref _fractions);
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
