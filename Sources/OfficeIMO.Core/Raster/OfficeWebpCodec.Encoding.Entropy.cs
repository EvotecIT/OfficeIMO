namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    private const int Vp8lLengthPrefixCount = 24;
    private const int Vp8lDistancePrefixCount = 40;
    private const int Vp8lMaximumCacheBits = 10;

    private static readonly float[] Vp8lNLog2NTable = CreateVp8lNLog2NTable(4096);

    private static double Log2(double value) => Math.Log(value) * 1.4426950408889634;

    private static float[] CreateVp8lNLog2NTable(int size) {
        var table = new float[size];
        for (int index = 1; index < size; index++) table[index] = (float)(index * Log2(index));
        return table;
    }

    private static double NLog2N(long value) => value < Vp8lNLog2NTable.Length ? Vp8lNLog2NTable[value] : value * Log2(value);

    private static double Vp8lShannonBits(int[] counts, int offset, int length) {
        long total = 0;
        double sum = 0;
        for (int index = offset; index < offset + length; index++) {
            int count = counts[index];
            if (count == 0) {
                index = SkipVp8lZeros(counts, index + 1, offset + length) - 1;
                continue;
            }
            total += count;
            sum += NLog2N(count);
        }
        return NLog2N(total) - sum;
    }

    /// <summary>Symbol counts of one prefix-code group: green with lengths and cache indices, red, blue, alpha, distance.</summary>
    private sealed class Vp8lHistogram {
        // Made when bits are first estimated, after the counting is done; adding another histogram drops it.
        private Vp8lHistogramSummary? _summary;

        internal Vp8lHistogram(int cacheBits) {
            Green = new int[256 + Vp8lLengthPrefixCount + (cacheBits > 0 ? 1 << cacheBits : 0)];
        }

        /// <summary>A copy that no longer stands for a single tile.</summary>
        internal Vp8lHistogram(Vp8lHistogram source) {
            Green = new int[source.Green.Length];
            Add(source);
        }

        /// <summary>Whether these are the counts of one entropy tile, which merging must not change.</summary>
        internal bool IsTile { get; set; }
        internal int[] Green { get; }
        internal int[] Red { get; } = new int[256];
        internal int[] Blue { get; } = new int[256];
        internal int[] Alpha { get; } = new int[256];
        internal int[] Distance { get; } = new int[Vp8lDistancePrefixCount];
        internal double Cost { get; set; }

        internal int[] Alphabet(int index) => index switch {
            0 => Green,
            1 => Red,
            2 => Blue,
            3 => Alpha,
            _ => Distance
        };

        internal void AddLiteral(uint color) {
            Green[(color >> 8) & 255]++;
            Red[(color >> 16) & 255]++;
            Blue[color & 255]++;
            Alpha[color >> 24]++;
        }

        internal void AddCacheIndex(int index) => Green[256 + Vp8lLengthPrefixCount + index]++;

        internal void AddCopy(int length, int distanceCode) {
            GetVp8lPrefix(length, Vp8lLengthPrefixCount, out int prefix, out _, out _);
            GetVp8lPrefix(distanceCode, Vp8lDistancePrefixCount, out int distancePrefix, out _, out _);
            Green[256 + prefix]++;
            Distance[distancePrefix]++;
        }

        internal void Add(Vp8lHistogram other) {
            _summary = null;
            for (int alphabet = 0; alphabet < 5; alphabet++) {
                int[] target = Alphabet(alphabet), source = other.Alphabet(alphabet);
                for (int index = 0; index < target.Length; index++) target[index] += source[index];
            }
        }

        internal bool IsEmpty() {
            foreach (int count in Green) if (count != 0) return false;
            return true;
        }

        /// <summary>The estimated bits of this histogram, or of it and another one merged.</summary>
        internal double EstimateBits(Vp8lHistogram? other = null) {
            double bits = 0;
            for (int alphabet = 0; alphabet < 5; alphabet++) bits += EstimateBits(alphabet, other);
            return bits;
        }

        /// <summary>
        /// The estimated bits of one alphabet. Merging is weighed for thousands of pairs, so each histogram remembers which
        /// symbols it uses and what they add up to; only symbols that both histograms use are then looked at again.
        /// </summary>
        internal double EstimateBits(int alphabet, Vp8lHistogram? other = null) {
            Vp8lHistogramSummary own = _summary ??= new Vp8lHistogramSummary(this);
            ulong[] ownSymbols = own.Symbols[alphabet];
            long total = own.Totals[alphabet];
            double sum = own.Sums[alphabet];
            int[] ownCounts = Alphabet(alphabet), otherCounts = ownCounts;
            ulong[]? otherSymbols = null;
            if (other != null) {
                Vp8lHistogramSummary second = other._summary ??= new Vp8lHistogramSummary(other);
                otherSymbols = second.Symbols[alphabet];
                otherCounts = other.Alphabet(alphabet);
                total += second.Totals[alphabet];
                sum += second.Sums[alphabet];
            }
            int used = 0, zeroRuns = 0;
            ulong afterZero = 0;
            for (int word = 0; word < ownSymbols.Length; word++) {
                ulong symbols = ownSymbols[word];
                if (otherSymbols != null) {
                    ulong shared = symbols & otherSymbols[word];
                    symbols |= otherSymbols[word];
                    for (; shared != 0; shared &= shared - 1) {
                        int symbol = word * 64 + CountTrailingZeros(shared);
                        int first = ownCounts[symbol], second = otherCounts[symbol];
                        sum += NLog2N((long)first + second) - NLog2N(first) - NLog2N(second);
                    }
                }
                used += CountOnes(symbols);
                ulong zeros = ~symbols;
                int left = ownCounts.Length - word * 64;
                if (left < 64) zeros &= (1UL << left) - 1;
                zeroRuns += CountOnes(zeros & ~(zeros << 1 | afterZero));
                afterZero = zeros >> 63;
            }
            return EstimateVp8lAlphabetBits(total, sum, used, zeroRuns);
        }
    }

    /// <summary>Which symbols a histogram uses, a bit each, with every alphabet's count and sum of n * log2(n).</summary>
    private sealed class Vp8lHistogramSummary {
        internal Vp8lHistogramSummary(Vp8lHistogram histogram) {
            for (int alphabet = 0; alphabet < 5; alphabet++) {
                int[] counts = histogram.Alphabet(alphabet);
                var symbols = new ulong[(counts.Length + 63) / 64];
                long total = 0;
                double sum = 0;
                for (int index = SkipVp8lZeros(counts, 0, counts.Length); index < counts.Length; index = SkipVp8lZeros(counts, index + 1, counts.Length)) {
                    int count = counts[index];
                    if (count == 0) continue;
                    symbols[index >> 6] |= 1UL << (index & 63);
                    total += count;
                    sum += NLog2N(count);
                }
                Symbols[alphabet] = symbols;
                Totals[alphabet] = total;
                Sums[alphabet] = sum;
            }
        }

        internal ulong[][] Symbols { get; } = new ulong[5][];
        internal long[] Totals { get; } = new long[5];
        internal double[] Sums { get; } = new double[5];
    }

    // Most symbols of most histograms are never used. Skips whole blocks of them; the caller sees to the rest.
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    private static int SkipVp8lZeros(int[] counts, int index, int end) {
#if NET8_0_OR_GREATER
        if (!System.Runtime.Intrinsics.Vector128.IsHardwareAccelerated) return index;
        while (index <= end - 8) {
            var block = System.Runtime.Intrinsics.Vector256.Create<int>(counts.AsSpan(index, 8));
            if (block != System.Runtime.Intrinsics.Vector256<int>.Zero) break;
            index += 8;
        }
#endif
        return index;
    }

    // Entropy bits of the symbols plus an approximation of the prefix-code header that describes them.
    private static double EstimateVp8lAlphabetBits(int[] counts, int offset, int length) {
        long total = 0;
        double sum = 0;
        int used = 0, zeroRuns = 0;
        bool inZeros = false;
        for (int index = offset; index < offset + length; index++) {
            int count = counts[index];
            if (count == 0) {
                if (!inZeros) zeroRuns++;
                inZeros = true;
                index = SkipVp8lZeros(counts, index + 1, offset + length) - 1;
                continue;
            }
            inZeros = false;
            used++;
            total += count;
            sum += NLog2N(count);
        }
        return EstimateVp8lAlphabetBits(total, sum, used, zeroRuns);
    }

    // The sum is that of n * log2(n) over the used symbols.
    private static double EstimateVp8lAlphabetBits(long total, double sum, int used, int zeroRuns) {
        if (used <= 1) return used == 0 ? 4 : 12;
        if (used == 2) return total + 20;
        double entropy = Math.Max(NLog2N(total) - sum, total);
        return entropy + 24 + used * 3.0 + zeroRuns * 6.0;
    }

    // Visitors are structs, so each walk below is compiled with its visitor inlined.
    private interface IVp8lTokenVisitor {
        void Visit(int position, ulong token, int cacheIndex);
    }

    /// <summary>Looks up a value per tile for positions that only move forward; without tiles it is always zero.</summary>
    private struct Vp8lTileCursor {
        private readonly int[]? _values;
        private readonly int _bits, _columns, _width;
        private int _row, _rowStart;

        internal Vp8lTileCursor(int[]? values, int bits, int columns, int width) {
            _values = values;
            _bits = bits;
            _columns = columns;
            _width = width;
            _row = 0;
            _rowStart = 0;
        }

        internal int ValueAt(int position) {
            if (_values == null) return 0;
            while (position - _rowStart >= _width) {
                _rowStart += _width;
                _row++;
            }
            return _values[(_row >> _bits) * _columns + ((position - _rowStart) >> _bits)];
        }
    }

    private struct Vp8lTokenCounter : IVp8lTokenVisitor {
        private readonly Vp8lHistogram[] _histograms;
        private Vp8lTileCursor _tile;

        internal Vp8lTokenCounter(Vp8lHistogram[] histograms, Vp8lTileCursor tile) {
            _histograms = histograms;
            _tile = tile;
        }

        public void Visit(int position, ulong token, int cacheIndex) {
            Vp8lHistogram histogram = _histograms[_tile.ValueAt(position)];
            if (Vp8lTokens.IsCopy(token)) histogram.AddCopy(Vp8lTokens.Length(token), Vp8lTokens.DistanceCode(token));
            else if (cacheIndex >= 0) histogram.AddCacheIndex(cacheIndex);
            else histogram.AddLiteral(Vp8lTokens.Color(token));
        }
    }

    /// <summary>
    /// Walks the tokens with the colour cache of the given size, reporting each token's start pixel.
    /// Without tokens, every pixel is a literal. A band continues with the cache that the bands before it left.
    /// </summary>
    private static void ReplayVp8lTokens<TVisitor>(Vp8lTokens? tokens, uint[] pixels, int cacheBits, ref TVisitor visitor,
        CancellationToken cancellationToken, uint[]? carriedCache = null, bool keepCache = false) where TVisitor : struct, IVp8lTokenVisitor {
        uint[] cache = cacheBits == 0 ? Array.Empty<uint>() : carriedCache == null ? new uint[1 << cacheBits]
            : keepCache ? carriedCache : (uint[])carriedCache.Clone();
        int shift = 32 - cacheBits;
        int position = 0, checkpoint = 0;
        int tokenCount = tokens?.Count ?? pixels.Length;
        for (int index = 0; index < tokenCount; index++) {
            // Checked by pixels walked, since one copy can cover thousands of them.
            if (position >= checkpoint) {
                cancellationToken.ThrowIfCancellationRequested();
                checkpoint = position + 4096;
            }
            ulong token = tokens == null ? pixels[index] : tokens[index];
            if (Vp8lTokens.IsCopy(token)) {
                int length = Vp8lTokens.Length(token);
                visitor.Visit(position, token, -1);
                if (cacheBits != 0) {
                    for (int offset = length - tokens!.CachedLength(token); offset < length; offset++) {
                        uint color = pixels[position + offset];
                        cache[(int)((0x1E35A7BDU * color) >> shift)] = color;
                    }
                }
                position += length;
            } else {
                uint color = Vp8lTokens.Color(token);
                int cacheIndex = -1;
                if (cacheBits != 0) {
                    int slot = (int)((0x1E35A7BDU * color) >> shift);
                    if (cache[slot] == color) cacheIndex = slot;
                    else cache[slot] = color;
                }
                visitor.Visit(position, token, cacheIndex);
                position++;
            }
        }
    }

    /// <summary>
    /// Picks the colour cache size whose single-group estimate is smallest, simulating all sizes in one pass,
    /// and reports that estimate with the copies' extra bits. Without tokens, every pixel is a literal.
    /// </summary>
    private static int SelectVp8lCacheBits(Vp8lTokens? tokens, uint[] pixels, int maximumBits, Vp8lWorkspace workspace,
        CancellationToken cancellationToken, out double estimatedBits, bool onlyLargest = false) {
        maximumBits = Math.Max(0, maximumBits);
        // Comparing candidates needs only a rough figure: no cache and the largest one.
        int firstBits = onlyLargest ? Math.Max(1, maximumBits) : 1;
        long extraBits = 0;
        // A cache slot holds the latest colour with its hash prefix. When a small cache holds the pixel's
        // colour, every larger one does too, so each literal is counted once, under the smallest cache that
        // hits, and the histogram of each size is a running sum over the larger ones.
        const int channels = 4 * 256;
        int buckets = maximumBits == 0 ? 1 : maximumBits - firstBits + 2;
        int[] literals = workspace.ClearedLiterals(buckets * channels);
        // The cache of a size, and its hits per slot, start at the index equal to its slot count.
        uint[] caches = workspace.ClearedCaches(2 << maximumBits);
        int[] hits = workspace.ClearedHits(2 << maximumBits);
        var lengthCounts = new int[Vp8lLengthPrefixCount];
        var distanceCounts = new int[Vp8lDistancePrefixCount];
        int position = 0, checkpoint = 0;
        int tokenCount = tokens?.Count ?? pixels.Length;
        if (tokens == null && onlyLargest && maximumBits > 0) {
            CountVp8lLiterals(pixels, literals, caches, hits, maximumBits, cancellationToken);
            tokenCount = 0;
        }
        for (int index = 0; index < tokenCount; index++) {
            // Checked by pixels walked, since one copy can cover thousands of them.
            if (position >= checkpoint) {
                cancellationToken.ThrowIfCancellationRequested();
                checkpoint = position + 4096;
            }
            ulong token = tokens == null ? pixels[index] : tokens[index];
            if (Vp8lTokens.IsCopy(token)) {
                int length = Vp8lTokens.Length(token);
                GetVp8lPrefix(length, Vp8lLengthPrefixCount, out int lengthPrefix, out int lengthExtra, out _);
                GetVp8lPrefix(Vp8lTokens.DistanceCode(token), Vp8lDistancePrefixCount, out int distancePrefix, out int distanceExtra, out _);
                lengthCounts[lengthPrefix]++;
                distanceCounts[distancePrefix]++;
                extraBits += lengthExtra + distanceExtra;
                StoreVp8lColors(caches, pixels, position + length - tokens!.CachedLength(token), position + length, firstBits, maximumBits);
                position += length;
            } else {
                uint color = Vp8lTokens.Color(token);
                int hitBits = StoreVp8lColor(caches, color, firstBits, maximumBits);
                int bucket = (hitBits - firstBits) * channels;
                literals[bucket + (int)((color >> 8) & 255)]++;
                literals[bucket + 256 + (int)((color >> 16) & 255)]++;
                literals[bucket + 512 + (int)(color & 255)]++;
                literals[bucket + 768 + (int)(color >> 24)]++;
                uint hash = 0x1E35A7BDU * color;
                for (int bits = hitBits; bits <= maximumBits; bits++) hits[(1 << bits) + (int)(hash >> (32 - bits))]++;
                position++;
            }
        }
        int best = 0;
        double bestBits = double.MaxValue;
        double distanceBits = EstimateVp8lAlphabetBits(distanceCounts, 0, distanceCounts.Length);
        var green = new int[256 + Vp8lLengthPrefixCount + (1 << maximumBits)];
        Array.Copy(lengthCounts, 0, green, 256, Vp8lLengthPrefixCount);
        var others = new int[3 * 256];
        for (int bucket = buckets - 1; bucket >= 0; bucket--) {
            int source = bucket * channels;
            for (int value = 0; value < 256; value++) green[value] += literals[source + value];
            for (int value = 0; value < others.Length; value++) others[value] += literals[source + 256 + value];
            int bits = bucket == 0 ? 0 : firstBits + bucket - 1;
            int slots = bits == 0 ? 0 : 1 << bits;
            Array.Copy(hits, slots, green, 256 + Vp8lLengthPrefixCount, slots);
            double estimate = 0;
            estimate += EstimateVp8lAlphabetBits(green, 0, 256 + Vp8lLengthPrefixCount + slots);
            for (int channel = 0; channel < 3; channel++) estimate += EstimateVp8lAlphabetBits(others, channel * 256, 256);
            estimate += distanceBits;
            estimate += bits == 0 ? 1 : 5;
            // Sizes are tried from the largest down, and the smaller one wins a tie.
            if (estimate <= bestBits) {
                bestBits = estimate;
                best = bits;
            }
        }
        estimatedBits = bestBits + extraBits;
        return best;
    }

    // Counts every pixel as a literal against one cache size: the first bucket takes the hits, the second the rest.
    private static void CountVp8lLiterals(uint[] pixels, int[] literals, uint[] caches, int[] hits, int bits,
        CancellationToken cancellationToken) {
        const int channels = 4 * 256;
        int slots = 1 << bits, shift = 32 - bits;
        for (int index = 0; index < pixels.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int end = Math.Min(pixels.Length, index + 4096);
            while (index < end) {
                uint color = pixels[index];
                int slot = slots + (int)((0x1E35A7BDU * color) >> shift);
                int bucket = 0;
                if (caches[slot] != color) {
                    caches[slot] = color;
                    bucket = channels;
                    hits[slot]--;
                }
                // A run of one color is one hit after another once the cache holds it.
                int repeats = 1;
                for (index++; index < end && bucket == 0 && pixels[index] == color; index++) repeats++;
                literals[bucket + (int)((color >> 8) & 255)] += repeats;
                literals[bucket + 256 + (int)((color >> 16) & 255)] += repeats;
                literals[bucket + 512 + (int)(color & 255)] += repeats;
                literals[bucket + 768 + (int)(color >> 24)] += repeats;
                hits[slot] += repeats;
            }
        }
    }

    /// <summary>
    /// Whether coding every pixel as a literal or cache index is certain to take at least <paramref name="bits"/>:
    /// green has two symbols or more when the pixels differ in green, and each pixel then takes a bit at least.
    /// </summary>
    private static bool LiteralsTakeAtLeast(double bits, uint[] pixels) {
        if (bits > pixels.Length) return false;
        uint first = pixels[0];
        for (int index = 1; index < pixels.Length; index++) {
            if (((pixels[index] ^ first) & 0xFF00U) != 0) return true;
        }
        return false;
    }

    // The colors of a copy; one that repeats changes nothing after its first pixel.
    private static void StoreVp8lColors(uint[] caches, uint[] pixels, int start, int end, int firstBits, int maximumBits) {
        if (firstBits == maximumBits) {
            // One cache needs no comparison: storing a color it already holds is as good as finding it.
            int slots = 1 << firstBits, shift = 32 - firstBits;
            for (int index = start; index < end; index++) {
                uint color = pixels[index];
                caches[slots + (int)((0x1E35A7BDU * color) >> shift)] = color;
            }
            return;
        }
        uint previous = ~pixels[start];
        for (int index = start; index < end; index++) {
            uint color = pixels[index];
            if (color == previous) {
#if NET8_0_OR_GREATER
                index = SkipVp8lRepeats(pixels, index, end);
                color = pixels[index];
                if (color == previous) continue;
#else
                continue;
#endif
            }
            StoreVp8lColor(caches, color, firstBits, maximumBits);
            previous = color;
        }
    }

    // Puts the colour in every cache and returns the smallest size that already held it, or one past the largest.
    // Larger caches than that one hold it too, so they need no write.
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    private static int StoreVp8lColor(uint[] caches, uint color, int firstBits, int maximumBits) {
        uint hash = 0x1E35A7BDU * color;
        int bits = firstBits;
        for (; bits <= maximumBits; bits++) {
            int slot = (1 << bits) + (int)(hash >> (32 - bits));
            if (caches[slot] == color) break;
            caches[slot] = color;
        }
        return bits;
    }

    /// <summary>The prefix-code groups of an image and, with more than one, the tile map that selects them.</summary>
    private sealed class Vp8lEntropyPlan {
        internal Vp8lEntropyPlan(Vp8lHistogram[] groups, int bits, int columns, int[]? tileGroups) {
            Groups = groups;
            Bits = bits;
            Columns = columns;
            TileGroups = tileGroups;
        }

        internal Vp8lHistogram[] Groups { get; }
        internal int Bits { get; }
        internal int Columns { get; }
        internal int[]? TileGroups { get; }
    }

    private static Vp8lEntropyPlan CreateVp8lSingleGroupPlan(Vp8lTokens? tokens, uint[] pixels, int cacheBits,
        CancellationToken cancellationToken, uint[]? carriedCache = null) {
        var histogram = new Vp8lHistogram(cacheBits);
        var groups = new[] { histogram };
        var counter = new Vp8lTokenCounter(groups, default);
        ReplayVp8lTokens(tokens, pixels, cacheBits, ref counter, cancellationToken, carriedCache);
        return new Vp8lEntropyPlan(groups, 0, 0, null);
    }

    /// <summary>
    /// Splits the image into tiles, gives each tile its own histogram, and merges histograms while merging
    /// saves more bits than the extra header it removes costs: cheap merges within entropy bins first,
    /// then the best pair at a time, then a pass that moves each tile to the group that codes it best.
    /// </summary>
    private static Vp8lEntropyPlan CreateVp8lEntropyPlan(Vp8lTokens? tokens, uint[] pixels, int width, int height,
        int cacheBits, int maximumTiles, int exactClusters, CancellationToken cancellationToken, uint[]? carriedCache = null, int tileBits = 0) {
        int bits = tileBits == 0 ? 2 : tileBits;
        while (tileBits == 0 && bits < 9 && (long)DivideRoundUp(width, 1 << bits) * DivideRoundUp(height, 1 << bits) > maximumTiles) bits++;
        int columns = DivideRoundUp(width, 1 << bits), rows = DivideRoundUp(height, 1 << bits);
        if (columns * rows <= 1) return CreateVp8lSingleGroupPlan(tokens, pixels, cacheBits, cancellationToken, carriedCache);
        var tiles = new Vp8lHistogram[columns * rows];
        var tileIndexes = new int[tiles.Length];
        for (int index = 0; index < tiles.Length; index++) {
            tiles[index] = new Vp8lHistogram(cacheBits) { IsTile = true };
            tileIndexes[index] = index;
        }
        var counter = new Vp8lTokenCounter(tiles, new Vp8lTileCursor(tileIndexes, bits, columns, width));
        ReplayVp8lTokens(tokens, pixels, cacheBits, ref counter, cancellationToken, carriedCache);

        // Each cluster starts as one non-empty tile; empty tiles join whatever group is first.
        var clusters = new List<Vp8lHistogram>();
        var tileCluster = new int[tiles.Length];
        for (int index = 0; index < tiles.Length; index++) {
            if (tiles[index].IsEmpty()) {
                tileCluster[index] = -1;
                continue;
            }
            tiles[index].Cost = tiles[index].EstimateBits();
            tileCluster[index] = clusters.Count;
            clusters.Add(tiles[index]);
        }
        if (clusters.Count <= 1) return CreateVp8lSingleGroupPlan(tokens, pixels, cacheBits, cancellationToken, carriedCache);
        var owner = new int[clusters.Count];
        for (int index = 0; index < owner.Length; index++) owner[index] = index;

        MergeVp8lEntropyBins(clusters, owner, exactClusters, cancellationToken);
        MergeVp8lSampledPairs(clusters, owner, exactClusters, cancellationToken);
        MergeVp8lBestPairs(clusters, owner, cancellationToken);

        // Resolve each tile's surviving cluster, then let every tile move to the cluster that codes it best.
        var alive = new List<int>();
        var renumber = new int[clusters.Count];
        for (int index = 0; index < clusters.Count; index++) {
            renumber[index] = -1;
            if (owner[index] == index) {
                renumber[index] = alive.Count;
                alive.Add(index);
            }
        }
        var groups = new Vp8lHistogram[alive.Count];
        for (int index = 0; index < groups.Length; index++) groups[index] = clusters[alive[index]];
        var tileGroups = new int[tiles.Length];
        for (int index = 0; index < tiles.Length; index++) {
            tileGroups[index] = tileCluster[index] < 0 ? 0 : renumber[Find(owner, tileCluster[index])];
        }
        if (groups.Length > 1) {
            RefineVp8lTileGroups(tiles, tileGroups, ref groups, cacheBits, cancellationToken);
        }
        if (groups.Length == 1) return CreateVp8lSingleGroupPlan(tokens, pixels, cacheBits, cancellationToken, carriedCache);
        return new Vp8lEntropyPlan(groups, bits, columns, tileGroups);
    }

    private static int Find(int[] owner, int index) {
        while (owner[index] != index) index = owner[index] = owner[owner[index]];
        return index;
    }

    private static void Merge(List<Vp8lHistogram> clusters, int[] owner, int target, int source, double cost) {
        if (clusters[target].IsTile) {
            // The tile keeps its own counts for the refinement, so its cluster grows in a copy.
            var merged = new Vp8lHistogram(clusters[target]);
            clusters[target] = merged;
        }
        clusters[target].Add(clusters[source]);
        clusters[target].Cost = cost;
        owner[source] = target;
    }

    // Histograms with similar shares of literal, red and blue information merge first, cheaply.
    private static void MergeVp8lEntropyBins(List<Vp8lHistogram> clusters, int[] owner, int exactClusters,
        CancellationToken cancellationToken) {
        if (clusters.Count <= exactClusters) return;
        var binOwner = new Dictionary<int, int>();
        for (int index = 0; index < clusters.Count; index++) {
            if ((index & 63) == 0) cancellationToken.ThrowIfCancellationRequested();
            Vp8lHistogram histogram = clusters[index];
            double green = histogram.EstimateBits(0);
            double red = histogram.EstimateBits(1);
            double blue = histogram.EstimateBits(2);
            double total = green + red + blue + 1;
            int key = Quantize(green / total) * 64 + Quantize(red / total) * 8 + Quantize(blue / total);
            if (!binOwner.TryGetValue(key, out int target)) {
                binOwner[key] = index;
                continue;
            }
            double merged = clusters[target].EstimateBits(histogram);
            if (merged < clusters[target].Cost + histogram.Cost) Merge(clusters, owner, target, index, merged);
        }

        static int Quantize(double share) => Math.Min(7, (int)(share * 8));
    }

    // Deterministic random pairs bring a large cluster count within reach of the exact search.
    private static void MergeVp8lSampledPairs(List<Vp8lHistogram> clusters, int[] owner, int exactClusters,
        CancellationToken cancellationToken) {
        var alive = new List<int>();
        for (int index = 0; index < clusters.Count; index++) if (owner[index] == index) alive.Add(index);
        uint state = 0x9E3779B9U;
        int failures = 0;
        while (alive.Count > exactClusters && failures < alive.Count * 2) {
            cancellationToken.ThrowIfCancellationRequested();
            int first = (int)(Next() % (uint)alive.Count), second = (int)(Next() % (uint)alive.Count);
            if (first == second) continue;
            int target = alive[first], source = alive[second];
            double merged = clusters[target].EstimateBits(clusters[source]);
            if (merged < clusters[target].Cost + clusters[source].Cost) {
                Merge(clusters, owner, target, source, merged);
                alive[second] = alive[alive.Count - 1];
                alive.RemoveAt(alive.Count - 1);
                failures = 0;
            } else {
                failures++;
            }
        }
        // Whatever is still above the exact limit merges with the pair that costs least.
        while (alive.Count > exactClusters) {
            cancellationToken.ThrowIfCancellationRequested();
            int target = alive[0], bestSecond = 1;
            double bestDelta = double.MaxValue, bestMerged = 0;
            for (int second = 1; second < alive.Count; second++) {
                double merged = clusters[target].EstimateBits(clusters[alive[second]]);
                double delta = merged - clusters[target].Cost - clusters[alive[second]].Cost;
                if (delta < bestDelta) {
                    bestDelta = delta;
                    bestMerged = merged;
                    bestSecond = second;
                }
            }
            Merge(clusters, owner, target, alive[bestSecond], bestMerged);
            alive[bestSecond] = alive[alive.Count - 1];
            alive.RemoveAt(alive.Count - 1);
        }

        uint Next() {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            return state;
        }
    }

    private static void MergeVp8lBestPairs(List<Vp8lHistogram> clusters, int[] owner, CancellationToken cancellationToken) {
        var alive = new List<int>();
        for (int index = 0; index < clusters.Count; index++) if (owner[index] == index) alive.Add(index);
        int count = alive.Count;
        if (count < 2) return;
        // gains[i, j] (i < j) is the bit saving of merging alive[i] and alive[j].
        var gains = new double[count * count];
        var merged = new double[count * count];
        for (int first = 0; first < count; first++) {
            cancellationToken.ThrowIfCancellationRequested();
            for (int second = first + 1; second < count; second++) SetGain(first, second);
        }
        var removed = new bool[count];
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int bestFirst = -1, bestSecond = -1;
            double bestGain = 0;
            for (int first = 0; first < count; first++) {
                if (removed[first]) continue;
                for (int second = first + 1; second < count; second++) {
                    if (removed[second]) continue;
                    double gain = gains[first * count + second];
                    if (gain > bestGain) {
                        bestGain = gain;
                        bestFirst = first;
                        bestSecond = second;
                    }
                }
            }
            if (bestFirst < 0) return;
            Merge(clusters, owner, alive[bestFirst], alive[bestSecond], merged[bestFirst * count + bestSecond]);
            removed[bestSecond] = true;
            for (int other = 0; other < count; other++) {
                if (other == bestFirst || removed[other]) continue;
                if (other < bestFirst) SetGain(other, bestFirst);
                else SetGain(bestFirst, other);
            }
        }

        void SetGain(int first, int second) {
            Vp8lHistogram a = clusters[alive[first]], b = clusters[alive[second]];
            double cost = a.EstimateBits(b);
            merged[first * count + second] = cost;
            gains[first * count + second] = a.Cost + b.Cost - cost;
        }
    }

    // Moves each tile to the group whose code is cheapest for it, keeps the result only when the estimate drops.
    private static void RefineVp8lTileGroups(Vp8lHistogram[] tiles, int[] tileGroups, ref Vp8lHistogram[] groups,
        int cacheBits, CancellationToken cancellationToken) {
        int groupCount = groups.Length;
        var tables = new float[groupCount][][];
        for (int group = 0; group < groupCount; group++) {
            tables[group] = new float[5][];
            for (int alphabet = 0; alphabet < 5; alphabet++) {
                int[] counts = groups[group].Alphabet(alphabet);
                long total = 0;
                foreach (int count in counts) total += count;
                var table = new float[counts.Length];
                double missing = Log2(total + 2) + 4;
                for (int symbol = 0; symbol < counts.Length; symbol++) {
                    table[symbol] = counts[symbol] == 0 ? (float)missing : (float)Log2((double)total / counts[symbol]);
                }
                tables[group][alphabet] = table;
            }
        }
        var moved = new int[tiles.Length];
        for (int tile = 0; tile < tiles.Length; tile++) {
            if ((tile & 63) == 0) cancellationToken.ThrowIfCancellationRequested();
            Vp8lHistogram histogram = tiles[tile];
            int best = tileGroups[tile];
            if (histogram.IsEmpty()) {
                moved[tile] = best;
                continue;
            }
            double bestBits = double.MaxValue;
            for (int group = 0; group < groupCount; group++) {
                double bits = 0;
                for (int alphabet = 0; alphabet < 5; alphabet++) {
                    int[] counts = histogram.Alphabet(alphabet);
                    float[] table = tables[group][alphabet];
                    for (int symbol = 0; symbol < counts.Length; symbol++) {
                        if (counts[symbol] != 0) bits += counts[symbol] * table[symbol];
                    }
                }
                if (bits < bestBits) {
                    bestBits = bits;
                    best = group;
                }
            }
            moved[tile] = best;
        }

        var rebuilt = new Vp8lHistogram[groupCount];
        for (int group = 0; group < groupCount; group++) rebuilt[group] = new Vp8lHistogram(cacheBits);
        for (int tile = 0; tile < tiles.Length; tile++) rebuilt[moved[tile]].Add(tiles[tile]);
        var renumber = new int[groupCount];
        var kept = new List<Vp8lHistogram>();
        double before = 0, after = 0;
        foreach (Vp8lHistogram group in groups) before += group.Cost;
        for (int group = 0; group < groupCount; group++) {
            renumber[group] = -1;
            if (rebuilt[group].IsEmpty()) continue;
            rebuilt[group].Cost = rebuilt[group].EstimateBits();
            after += rebuilt[group].Cost;
            renumber[group] = kept.Count;
            kept.Add(rebuilt[group]);
        }
        if (after >= before || kept.Count == 0) return;
        for (int tile = 0; tile < tiles.Length; tile++) {
            int group = renumber[moved[tile]];
            tileGroups[tile] = group < 0 ? 0 : group;
        }
        groups = kept.ToArray();
    }
}
