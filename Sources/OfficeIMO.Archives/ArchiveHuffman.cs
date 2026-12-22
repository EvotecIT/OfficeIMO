namespace OfficeIMO.Archives;

internal static class ArchiveHuffman {
    /// <summary>Builds deterministic length-limited Huffman code lengths. At least two symbols receive codes,
    /// so every tree is complete as PKZIP-era decoders require.</summary>
    /// <remarks>Symbols are ordered by frequency, then by symbol, so equal inputs always give equal lengths.</remarks>
    internal static void BuildLengths(int[] sourceFrequencies, byte[] lengths, int maximumBits) {
        int count = sourceFrequencies.Length;
        Span<int> frequencies = count <= 512 ? stackalloc int[count] : new int[count];
        sourceFrequencies.AsSpan().CopyTo(frequencies);
        int used = 0;
        foreach (int frequency in frequencies) if (frequency > 0) used++;
        for (int symbol = 0; used < 2 && symbol < count; symbol++) if (frequencies[symbol] == 0) { frequencies[symbol] = 1; used++; }

        // Each key holds a frequency above the symbol, so sorting the keys orders by frequency and then by symbol.
#if NET8_0_OR_GREATER
        Span<long> keys = used <= 512 ? stackalloc long[used] : new long[used];
#else
        long[] keys = new long[used];
#endif
        Span<long> weights = used <= 512 ? stackalloc long[2 * used] : new long[2 * used];
        Span<int> parents = used <= 512 ? stackalloc int[2 * used] : new int[2 * used];
        Span<int> depths = used <= 512 ? stackalloc int[2 * used] : new int[2 * used];
        while (true) {
            Array.Clear(lengths, 0, lengths.Length);
            int leaves = 0;
            for (int symbol = 0; symbol < count; symbol++)
                if (frequencies[symbol] > 0) keys[leaves++] = ((long)frequencies[symbol] << 20) | (uint)symbol;
#if NET8_0_OR_GREATER
            keys.Slice(0, leaves).Sort();
#else
            Array.Sort(keys, 0, leaves);
#endif
            for (int index = 0; index < leaves; index++) weights[index] = keys[index] >> 20;
            int nextLeaf = 0, nextNode = leaves, created = leaves;
            while (created < 2 * leaves - 1) {
                int first = Take(weights, leaves, ref nextLeaf, ref nextNode, created);
                int second = Take(weights, leaves, ref nextLeaf, ref nextNode, created);
                weights[created] = weights[first] + weights[second];
                parents[first] = created; parents[second] = created;
                created++;
            }
            int root = 2 * leaves - 2;
            depths[root] = 0;
            int deepest = 0;
            for (int node = root - 1; node >= 0; node--) {
                depths[node] = depths[parents[node]] + 1;
                if (node < leaves && depths[node] > deepest) deepest = depths[node];
            }
            if (deepest <= maximumBits) {
                for (int index = 0; index < leaves; index++) lengths[(int)(keys[index] & 0xFFFFF)] = (byte)depths[index];
                return;
            }
            for (int symbol = 0; symbol < count; symbol++) if (frequencies[symbol] > 0) frequencies[symbol] = Math.Max(1, frequencies[symbol] >> 1);
        }
    }

    private static int Take(Span<long> weights, int leaves, ref int nextLeaf, ref int nextNode, int created) {
        if (nextLeaf < leaves && (nextNode >= created || weights[nextLeaf] <= weights[nextNode])) return nextLeaf++;
        return nextNode++;
    }
}
