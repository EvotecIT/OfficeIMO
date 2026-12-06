namespace OfficeIMO.Archives;

internal static class ArchiveHuffman {
    /// <summary>Builds deterministic length-limited Huffman code lengths. At least two symbols receive codes,
    /// so every tree is complete as PKZIP-era decoders require.</summary>
    internal static void BuildLengths(int[] sourceFrequencies, byte[] lengths, int maximumBits) {
        int count = sourceFrequencies.Length;
        var frequencies = (int[])sourceFrequencies.Clone();
        int used = frequencies.Count(value => value > 0);
        for (int symbol = 0; used < 2 && symbol < count; symbol++) if (frequencies[symbol] == 0) { frequencies[symbol] = 1; used++; }
        while (true) {
            Array.Clear(lengths, 0, lengths.Length);
            int[] symbols = Enumerable.Range(0, count).Where(symbol => frequencies[symbol] > 0)
                .OrderBy(symbol => frequencies[symbol]).ThenBy(symbol => symbol).ToArray();
            int leaves = symbols.Length;
            var weights = new long[2 * leaves];
            var parents = new int[2 * leaves];
            for (int index = 0; index < leaves; index++) weights[index] = frequencies[symbols[index]];
            int nextLeaf = 0, nextNode = leaves, created = leaves;
            while (created < 2 * leaves - 1) {
                int first = Take(weights, leaves, ref nextLeaf, ref nextNode, created);
                int second = Take(weights, leaves, ref nextLeaf, ref nextNode, created);
                weights[created] = weights[first] + weights[second];
                parents[first] = created; parents[second] = created;
                created++;
            }
            int root = 2 * leaves - 2;
            var depths = new int[2 * leaves];
            int deepest = 0;
            for (int node = root - 1; node >= 0; node--) {
                depths[node] = depths[parents[node]] + 1;
                if (node < leaves) deepest = Math.Max(deepest, depths[node]);
            }
            if (deepest <= maximumBits) {
                for (int index = 0; index < leaves; index++) lengths[symbols[index]] = (byte)depths[index];
                return;
            }
            for (int symbol = 0; symbol < count; symbol++) if (frequencies[symbol] > 0) frequencies[symbol] = Math.Max(1, frequencies[symbol] >> 1);
        }
    }

    private static int Take(long[] weights, int leaves, ref int nextLeaf, ref int nextNode, int created) {
        if (nextLeaf < leaves && (nextNode >= created || weights[nextLeaf] <= weights[nextNode])) return nextLeaf++;
        return nextNode++;
    }
}
