namespace OfficeIMO.Archives.Compression;

internal sealed partial class ZstandardBlockEncoder {
    private const int LiteralAlphabet = 36;
    private const int OffsetAlphabet = 32;
    private const int MatchAlphabet = 53;

    private sealed record TableEncoding(SequenceStates States, int Mode, byte[] Header);

    /// <summary>
    /// Picks the table that codes symbols with these <paramref name="frequencies"/> in the fewest bits:
    /// a symbol a table gives n of its 2^log states costs log - log2(n) bits.
    /// </summary>
    private static TableEncoding ChooseTable(ReadOnlySpan<int> frequencies, int total, int maxLog,
        SequenceStates predefined, SequenceStates? previous) {
        int used = 0;
        int last = 0;
        for (int symbol = 0; symbol < frequencies.Length; symbol++) {
            if (frequencies[symbol] == 0) continue;
            used++;
            last = symbol;
        }

        var best = new TableEncoding(predefined, 0, Array.Empty<byte>());
        long bestCost = predefined.Cost(frequencies);
        if (previous != null) Consider(new TableEncoding(previous, 3, Array.Empty<byte>()), frequencies, ref best, ref bestCost);
        if (used == 1) {
            byte symbol = (byte)last;
            Consider(new TableEncoding(new SequenceStates(ZstandardFseTable.Rle(symbol)), 1, new[] { symbol }), frequencies, ref best, ref bestCost);
        } else if (total >= 8 || bestCost == long.MaxValue) {
            int log = Math.Min(maxLog, Math.Max(5, Log2((uint)total) - 1));
            if (used > (1 << log)) log++;
            Consider(BuildTable(frequencies, total, used, log), frequencies, ref best, ref bestCost);
        }
        return best;
    }

    private static void Consider(TableEncoding candidate, ReadOnlySpan<int> frequencies, ref TableEncoding best, ref long bestCost) {
        long cost = candidate.States.Cost(frequencies);
        if (cost == long.MaxValue) return;
        cost += (long)candidate.Header.Length * 8 * SequenceStates.CostUnit;
        if (cost >= bestCost) return;
        best = candidate;
        bestCost = cost;
    }

    private static TableEncoding BuildTable(ReadOnlySpan<int> frequencies, int total, int used, int log) {
        int capacity = 1 << log;
        var counts = new short[frequencies.Length];
        var remainders = new int[frequencies.Length];
        int assigned = 0;
        int alphabet = 0;
        for (int symbol = 0; symbol < frequencies.Length; symbol++) {
            if (frequencies[symbol] == 0) continue;
            // Allocate one slot to each represented symbol before proportional rounding.
            int share = (capacity - used) * frequencies[symbol];
            counts[symbol] = (short)(1 + share / total);
            remainders[symbol] = share % total;
            assigned += counts[symbol];
            alphabet = symbol + 1;
        }
        while (assigned < capacity) {
            int largest = 0;
            for (int symbol = 1; symbol < alphabet; symbol++) {
                if (remainders[symbol] > remainders[largest]) largest = symbol;
            }
            counts[largest]++;
            remainders[largest] = -1;
            assigned++;
        }
        for (int i = 0; i < alphabet; i++) {
            if (counts[i] == 1) counts[i] = -1;
        }

        byte[] header = DescribeFseTable(counts, alphabet, log);
        ZstandardFseTable states = ZstandardFseTable.Build(counts, alphabet, log, 0, "writer FSE table");
        return new TableEncoding(new SequenceStates(states), 2, header);
    }

    private static byte[] DescribeFseTable(short[] counts, int alphabet, int log) {
        var buffer = new byte[2 * alphabet + 1];
        var bits = new SequenceBits(buffer, 0);
        bits.Add(log - 5, 4);
        int threshold = 1 << log;
        int remaining = threshold + 1;
        int width = log + 1;
        int symbol = 0;
        while (symbol < alphabet) {
            int count = counts[symbol++];
            int value = count + 1;
            int shortLimit = 2 * threshold - 1 - remaining;
            if (value < shortLimit) bits.Add(value, width - 1);
            else bits.Add(value < threshold ? value : value + shortLimit, width);

            if (count == 0) {
                int run = 0;
                while (symbol < alphabet && counts[symbol] == 0) {
                    run++;
                    symbol++;
                }
                while (run >= 3) {
                    bits.Add(3, 2);
                    run -= 3;
                }
                bits.Add(run, 2);
            }
            remaining -= Math.Abs(count);
            while (remaining < threshold) {
                width--;
                threshold >>= 1;
            }
        }
        Array.Resize(ref buffer, bits.Flush());
        return buffer;
    }
}
