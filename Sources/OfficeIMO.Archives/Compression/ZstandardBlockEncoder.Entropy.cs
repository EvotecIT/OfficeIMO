namespace OfficeIMO.Archives.Compression;

internal sealed partial class ZstandardBlockEncoder {
    private const int LiteralAlphabet = 36;
    private const int OffsetAlphabet = 32;
    private const int MatchAlphabet = 53;

    private sealed record TableEncoding(SequenceStates States, int Mode, byte[] Header);

    private static TableEncoding ChooseTable(ReadOnlySpan<byte> symbols, int alphabet, int maxLog,
        SequenceStates predefined, SequenceStates? previous) {
        var frequencies = new int[alphabet];
        int used = 0;
        foreach (byte symbol in symbols) {
            if (frequencies[symbol]++ == 0) used++;
        }

        var best = new TableEncoding(predefined, 0, Array.Empty<byte>());
        int bestBits = TableCost(best, symbols);
        if (previous != null) Consider(new TableEncoding(previous, 3, Array.Empty<byte>()), symbols);
        if (used == 1) {
            byte symbol = symbols[0];
            Consider(new TableEncoding(new SequenceStates(ZstandardFseTable.Rle(symbol)), 1, new[] { symbol }), symbols);
        } else if (symbols.Length >= 8 || bestBits == int.MaxValue) {
            int log = Math.Min(maxLog, Math.Max(5, ZstandardDecoder.HighBit((uint)symbols.Length) - 1));
            if (used > (1 << log)) log++;
            Consider(BuildTable(frequencies, symbols.Length, used, log), symbols);
        }

        return best;

        void Consider(TableEncoding candidate, ReadOnlySpan<byte> input) {
            int bits = TableCost(candidate, input);
            if (bits >= bestBits) return;
            best = candidate;
            bestBits = bits;
        }
    }

    private static int TableCost(TableEncoding table, ReadOnlySpan<byte> symbols) {
        SequenceStates states = table.States;
        int bits = table.Header.Length * 8 + states.AccuracyLog;
        int next = 0;
        for (int index = symbols.Length - 1; index >= 0; index--) {
            int symbol = symbols[index];
            if (!states.Represents(symbol)) return int.MaxValue;
            next = states.PreviousState(symbol, next);
            if (index != symbols.Length - 1) bits += states.TransitionBits(next);
        }
        return bits;
    }

    private static TableEncoding BuildTable(int[] frequencies, int total, int used, int log) {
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
