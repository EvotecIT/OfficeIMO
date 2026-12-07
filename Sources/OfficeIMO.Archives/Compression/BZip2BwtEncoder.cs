namespace OfficeIMO.Archives.Compression;

/// <summary>Orders cyclic rotations: a radix sort on the first four bytes, then rounds that refine only the groups
/// still holding equal prefixes, each round comparing the group of the rotation that starts <c>h</c> bytes later
/// and doubling <c>h</c>.</summary>
internal sealed class BZip2BwtEncoder {
    private const int InsertionLimit = 16;
    private const int PrefixBytes = 4;
    private readonly int[] _order;
    // Each rotation's group, named by the last row the group occupies in the order. A rotation alone in its group
    // has found its final row.
    private readonly int[] _ranks;
    private readonly uint[] _keys;
    private readonly int[] _buckets = new int[65536];
    private const int RadixLimit = 128;
    private const int RadixBits = 10;
    private long[] _pairs = Array.Empty<long>();
    private long[] _sorted = Array.Empty<long>();
    private readonly int[] _radix = new int[1 << RadixBits];

    internal BZip2BwtEncoder(int capacity) {
        _order = new int[capacity];
        _ranks = new int[capacity];
        _keys = new uint[capacity];
    }

    /// <summary>Returns the reusable rotation order and the row occupied by the original rotation.</summary>
    internal int[] Sort(byte[] input, int length, CancellationToken token, out int origin) {
        int[] order = _order;
        if (length == 1) {
            order[0] = 0;
            origin = 0;
            return order;
        }
        SortByPrefix(input, length);
        for (int stride = PrefixBytes; stride < length; stride *= 2) {
            token.ThrowIfCancellationRequested();
            if (!Refine(stride, length)) break;
        }

        origin = _ranks[0];
        return order;
    }

    /// <summary>Sorts rotations by their first four bytes, low half then high half, and names the groups.</summary>
    private void SortByPrefix(byte[] input, int length) {
        uint[] keys = _keys;
        int[] order = _order;
        int[] ranks = _ranks;
        // Walking backwards, each key is the byte here followed by the first three bytes of the key after it; the
        // last key wraps to the start.
        uint key = 0;
        for (int i = PrefixBytes - 2; i >= 0; i--) key = (key >> 8) | (uint)input[i % length] << 24;
        for (int offset = length - 1; offset >= 0; offset--) {
            key = (key >> 8) | (uint)input[offset] << 24;
            keys[offset] = key;
        }

        // The low half goes through the rank array as scratch, then the high half lands in the order.
        Count(keys, length, 0);
        for (int offset = 0; offset < length; offset++) ranks[_buckets[keys[offset] & 0xffff]++] = offset;
        Count(keys, length, 16);
        for (int row = 0; row < length; row++) {
            int offset = ranks[row];
            order[_buckets[keys[offset] >> 16]++] = offset;
        }

        for (int row = length - 1; row >= 0;) {
            uint value = keys[order[row]];
            int end = row;
            while (row >= 0 && keys[order[row]] == value) ranks[order[row--]] = end;
        }
    }

    private void Count(uint[] keys, int length, int shift) {
        int[] buckets = _buckets;
        Array.Clear(buckets, 0, buckets.Length);
        for (int offset = 0; offset < length; offset++) buckets[(keys[offset] >> shift) & 0xffff]++;
        int start = 0;
        for (int value = 0; value < buckets.Length; value++) {
            int count = buckets[value];
            buckets[value] = start;
            start += count;
        }
    }

    /// <summary>Splits every group of equal rotations by the group of the rotation <paramref name="stride"/> bytes
    /// later. Returns whether any group still holds more than one rotation.</summary>
    private bool Refine(int stride, int length) {
        int[] order = _order;
        int[] ranks = _ranks;
        bool unsorted = false;
        for (int row = 0; row < length;) {
            int end = ranks[order[row]];
            if (end == row) {
                row++;
                continue;
            }
            int size = end - row + 1;
            if (_pairs.Length < size) _pairs = new long[Math.Max(size, Math.Min(length, 2 * _pairs.Length))];
            long[] pairs = _pairs;
            // Each entry carries the later group in its high half and the rotation in its low half, so a plain
            // sort of the numbers orders the rotations.
            for (int i = 0; i < size; i++) {
                int rotation = order[row + i];
                int shifted = rotation + stride;
                pairs[i] = (long)ranks[shifted < length ? shifted : shifted - length] << 32 | (uint)rotation;
            }
            if (size <= InsertionLimit) InsertionSort(pairs, size);
            else if (size < RadixLimit || length > 1 << 2 * RadixBits) Array.Sort(pairs, 0, size);
            else pairs = RadixSort(pairs, size);
            // Name each new group by its last row, writing from the end. The group's own entries were read above,
            // and every new name stays within the old group's rows, so other groups compare as before.
            for (int i = size - 1; i >= 0;) {
                long later = pairs[i] >> 32;
                int groupEnd = row + i;
                int first = i;
                while (i >= 0 && pairs[i] >> 32 == later) {
                    int rotation = (int)pairs[i];
                    order[row + i] = rotation;
                    ranks[rotation] = groupEnd;
                    i--;
                }
                if (first - i > 1) unsorted = true;
            }
            row = end + 1;
        }
        return unsorted;
    }

    /// <summary>Sorts by the later group alone, which is below 2^20, in two stable passes; rotations within a group
    /// keep the row order they had. Returns the array holding the result.</summary>
    private long[] RadixSort(long[] pairs, int size) {
        if (_sorted.Length < size) _sorted = new long[pairs.Length];
        long[] target = _sorted;
        int[] radix = _radix;
        const int mask = (1 << RadixBits) - 1;
        for (int shift = 32; shift < 32 + 2 * RadixBits; shift += RadixBits) {
            Array.Clear(radix, 0, radix.Length);
            for (int i = 0; i < size; i++) radix[(int)(pairs[i] >> shift) & mask]++;
            int start = 0;
            for (int digit = 0; digit < radix.Length; digit++) {
                int count = radix[digit];
                radix[digit] = start;
                start += count;
            }
            for (int i = 0; i < size; i++) {
                long value = pairs[i];
                target[radix[(int)(value >> shift) & mask]++] = value;
            }
            (pairs, target) = (target, pairs);
        }
        return pairs;
    }

    private static void InsertionSort(long[] values, int count) {
        for (int i = 1; i < count; i++) {
            long value = values[i];
            int j = i - 1;
            while (j >= 0 && values[j] > value) {
                values[j + 1] = values[j];
                j--;
            }
            values[j + 1] = value;
        }
    }
}
