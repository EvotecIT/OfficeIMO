using OfficeIMO.Compression;

namespace OfficeIMO.Archives.Compression;

/// <summary>Builds canonical Huffman codebooks and selector groups from the block's MTF symbols.</summary>
internal sealed class BZip2HuffmanEncoder {
    private const int AlphabetCapacity = 258;
    private const int GroupSize = 50;
    private const int MaximumCodeLength = 20;
    private const int CostBits = 10;
    private readonly int[] _frequencies = new int[AlphabetCapacity];
    private readonly int _iterations;

    internal BZip2HuffmanEncoder(int iterations) => _iterations = iterations;

    internal void Reset() => Array.Clear(_frequencies, 0, _frequencies.Length);

    internal void Count(int symbol) => _frequencies[symbol]++;

    internal void Write(BZip2BitEncoder output, ushort[] symbols, int count, int alphabetSize, CancellationToken token) {
        int groups = (count + GroupSize - 1) / GroupSize;
        var balanced = new Table(Enumerable.Repeat(1, alphabetSize).ToArray());
        var counts = new int[alphabetSize];
        for (int i = 0; i < alphabetSize; i++) counts[i] = _frequencies[i] + 1;
        var global = new Table(counts);
        Table[] best = { balanced, balanced };
        int bestBits = SingleCost(balanced);
        int globalBits = SingleCost(global);
        if (globalBits < bestBits) {
            best = new[] { global, global };
            bestBits = globalBits;
        }
        byte[] selectors = new byte[groups];

        if (_iterations > 0 && groups >= 4) {
            int tableCount = Math.Min(6, Math.Max(2, groups / 10 + 2));
            Table[] tables = SeedTables(tableCount, alphabetSize, symbols, count);
            var proposed = new byte[groups];
            for (int pass = 0; pass <= _iterations; pass++) {
                token.ThrowIfCancellationRequested();
                int cost = Assign(symbols, count, tables, proposed, alphabetSize, token, out int[][] frequencies);
                if (cost < bestBits) {
                    selectors = (byte[])proposed.Clone();
                    best = tables;
                    bestBits = cost;
                }
                if (pass < _iterations) tables = frequencies.Select(frequency => new Table(frequency)).ToArray();
            }
        }

        output.Write((uint)best.Length, 3);
        output.Write((uint)groups, 15);
        SelectorBits(selectors, best.Length, output);
        foreach (Table table in best) table.WriteLengths(output);
        for (int group = 0; group < groups; group++) {
            if ((group & 127) == 0) token.ThrowIfCancellationRequested();
            Table table = best[selectors[group]];
            uint[] codes = table.Codes;
            byte[] lengths = table.Lengths;
            int end = Math.Min(count, (group + 1) * GroupSize);
            for (int i = group * GroupSize; i < end; i++) {
                int symbol = symbols[i];
                output.Write(codes[symbol], lengths[symbol]);
            }
        }

        int SingleCost(Table table) {
            int bits = groups + 2 * table.HeaderBits;
            for (int symbol = 0; symbol < alphabetSize; symbol++) bits += _frequencies[symbol] * table.Lengths[symbol];
            return bits;
        }
    }

    private static Table[] SeedTables(int count, int alphabet, ushort[] symbols, int length) {
        var tables = new Table[count];
        for (int i = 0; i < count; i++) {
            int[] frequencies = Ones(alphabet);
            int start = (int)((long)length * i / count);
            int end = (int)((long)length * (i + 1) / count);
            for (int position = start; position < end; position++) frequencies[symbols[position]]++;
            tables[i] = new Table(frequencies);
        }
        return tables;
    }

    private static int Assign(ushort[] symbols, int count, Table[] tables, byte[] selectors, int alphabet,
        CancellationToken token, out int[][] frequencies) {
        var histogram = new int[tables.Length][];
        int bits = 0;
        for (int table = 0; table < tables.Length; table++) {
            histogram[table] = Ones(alphabet);
            bits += tables[table].HeaderBits;
        }
        // A group's cost under every table is summed at once: each symbol's code lengths sit side by side in one
        // number, ten bits per table, and a group of fifty codes of at most twenty bits fits in ten bits.
        var packed = new ulong[alphabet];
        for (int table = 0; table < tables.Length; table++) {
            byte[] lengths = tables[table].Lengths;
            for (int symbol = 0; symbol < alphabet; symbol++) packed[symbol] |= (ulong)lengths[symbol] << (CostBits * table);
        }
        for (int group = 0; group < selectors.Length; group++) {
            if ((group & 127) == 0) token.ThrowIfCancellationRequested();
            int start = group * GroupSize;
            int end = Math.Min(count, start + GroupSize);
            ulong costs = 0;
            for (int i = start; i < end; i++) costs += packed[symbols[i]];
            int bestTable = 0;
            int bestCost = int.MaxValue;
            for (int table = 0; table < tables.Length; table++) {
                int cost = (int)(costs >> (CostBits * table)) & ((1 << CostBits) - 1);
                if (cost < bestCost) {
                    bestCost = cost;
                    bestTable = table;
                }
            }
            selectors[group] = (byte)bestTable;
            bits += bestCost;
            int[] chosen = histogram[bestTable];
            for (int i = start; i < end; i++) chosen[symbols[i]]++;
        }
        frequencies = histogram;
        return bits + SelectorBits(selectors, tables.Length, null);
    }

    private static int[] Ones(int count) {
        var frequencies = new int[count];
        for (int i = 0; i < count; i++) frequencies[i] = 1;
        return frequencies;
    }

    private static int SelectorBits(byte[] selectors, int tables, BZip2BitEncoder? output) {
        Span<byte> order = stackalloc byte[6];
        for (int i = 0; i < tables; i++) order[i] = (byte)i;
        int bits = 0;
        foreach (byte value in selectors) {
            int rank = order.IndexOf(value);
            bits += rank + 1;
            if (output != null) {
                if (rank != 0) output.Write((1u << rank) - 1, rank);
                output.Write(0, 1);
            }
            for (int i = rank; i > 0; i--) order[i] = order[i - 1];
            order[0] = value;
        }
        return bits;
    }

    private sealed class Table {
        internal Table(int[] frequencies) {
            Lengths = new byte[frequencies.Length];
            HuffmanLengths.Build(frequencies, Lengths, MaximumCodeLength);
            Codes = new uint[frequencies.Length];
            uint code = 0;
            for (int length = 1; length <= MaximumCodeLength; length++) {
                for (int i = 0; i < Lengths.Length; i++) {
                    if (Lengths[i] == length) Codes[i] = code++;
                }
                code <<= 1;
            }
            HeaderBits = 5 + Lengths.Length;
            for (int i = 1; i < Lengths.Length; i++) HeaderBits += 2 * Math.Abs(Lengths[i] - Lengths[i - 1]);
        }

        internal byte[] Lengths { get; }
        internal uint[] Codes { get; }
        internal int HeaderBits { get; }

        internal void WriteLengths(BZip2BitEncoder output) {
            int current = Lengths[0];
            output.Write((uint)current, 5);
            foreach (byte length in Lengths) {
                while (current < length) {
                    output.Write(2, 2);
                    current++;
                }
                while (current > length) {
                    output.Write(3, 2);
                    current--;
                }
                output.Write(0, 1);
            }
        }
    }
}
