namespace OfficeIMO.Archives.Compression;

/// <summary>Orders cyclic rotations by prefix-rank doubling using bounded stable radix passes.</summary>
internal sealed class BZip2BwtEncoder {
    private readonly int[] _order;
    private readonly int[] _bySecondRank;
    private readonly int[] _initialRanks;
    private readonly int[] _updatedRanks;
    private readonly int[] _buckets;

    internal BZip2BwtEncoder(int capacity) {
        _order = new int[capacity];
        _bySecondRank = new int[capacity];
        _initialRanks = new int[capacity];
        _updatedRanks = new int[capacity];
        _buckets = new int[Math.Max(capacity, 256)];
    }

    /// <summary>Returns the reusable rotation order and the row occupied by the original rotation.</summary>
    internal int[] Sort(byte[] input, int length, CancellationToken token, out int origin) {
        int[] ranks = _initialRanks;
        int[] nextRanks = _updatedRanks;
        for (int offset = 0; offset < length; offset++) ranks[offset] = input[offset];

        _order[0] = 0;
        int rankCount = 256;
        for (int stride = 1; stride < length; stride *= 2) {
            token.ThrowIfCancellationRequested();
            SortPairs(ranks, rankCount, length, stride);
            rankCount = RankPairs(ranks, nextRanks, length, stride);
            if (rankCount == length) break;
            (ranks, nextRanks) = (nextRanks, ranks);
        }

        origin = Array.IndexOf(_order, 0, 0, length);
        return _order;
    }

    private void SortPairs(int[] ranks, int rankCount, int length, int stride) {
        PrepareBuckets(ranks, rankCount, length);
        // Starting in offset order leaves equal pairs in offset order after both stable passes.
        for (int offset = 0; offset < length; offset++) {
            int rank = ranks[Shift(offset, stride, length)];
            _bySecondRank[_buckets[rank]++] = offset;
        }

        PrepareBuckets(ranks, rankCount, length);
        for (int row = 0; row < length; row++) {
            int offset = _bySecondRank[row];
            _order[_buckets[ranks[offset]]++] = offset;
        }
    }

    private void PrepareBuckets(int[] ranks, int rankCount, int length) {
        Array.Clear(_buckets, 0, rankCount);
        for (int offset = 0; offset < length; offset++) _buckets[ranks[offset]]++;
        int start = 0;
        for (int rank = 0; rank < rankCount; rank++) {
            int count = _buckets[rank];
            _buckets[rank] = start;
            start += count;
        }
    }

    private int RankPairs(int[] ranks, int[] nextRanks, int length, int stride) {
        int previousFirst = -1;
        int previousSecond = -1;
        int rank = -1;
        for (int row = 0; row < length; row++) {
            int offset = _order[row];
            int first = ranks[offset];
            int second = ranks[Shift(offset, stride, length)];
            if (first != previousFirst || second != previousSecond) {
                rank++;
                previousFirst = first;
                previousSecond = second;
            }
            nextRanks[offset] = rank;
        }
        return rank + 1;
    }

    private static int Shift(int offset, int stride, int length) {
        int shifted = offset + stride;
        return shifted < length ? shifted : shifted - length;
    }
}
