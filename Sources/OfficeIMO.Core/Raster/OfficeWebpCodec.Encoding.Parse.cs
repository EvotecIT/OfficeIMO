namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    // Inside a match at least this long, the next pixel reuses it (one shorter) instead of searching.
    private const int Vp8lReuseMatchLength = 32;
    // A copy is tried at every length up to this, and at its full length.
    private const int Vp8lParseShortLengths = 16;
    // A step holds a copy length of up to 4096 pixels and, above it, where the copy comes from.
    private const ushort Vp8lStepLength = 0x1FFF;
    private const ushort Vp8lStepFromLeft = 0x2000;
    private const ushort Vp8lStepFromRow = 0x4000;

    /// <summary>
    /// Cost-based parse. Each pixel's longest match is found once; a shortest-path pass then chooses
    /// literals, cache hits and copies by the bits each would take under a code fitted to the previous
    /// parse (the first one greedy). The colour cache receives every pixel however it was coded, so
    /// whether a pixel hits the cache does not depend on the parse.
    /// </summary>
    private static Vp8lTokens CreateVp8lCostedTokens(uint[] pixels, int width, Vp8lEncoderSettings settings, bool literalsPay,
        Vp8lWorkspace workspace, CancellationToken cancellationToken, out int cacheBits, int? fixedCacheBits = null) {
        int count = pixels.Length;
        int attempts = literalsPay ? 2 : settings.MatchAttempts;
        int maximumCacheBits = settings.MaximumCacheBits, passes = settings.ParsePasses;
        bool bothStarts = settings.TryBothParseStarts;
        var matcher = new Vp8lMatcher(pixels, width, attempts, workspace);
        ushort[] lengths = workspace.Lengths(count);
        int[] distances = workspace.Distances(count);
        int previousLength = 0, previousDistance = 0;
        for (int position = 0; position < count; position++) {
            if ((position & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            int length, distance;
            if (previousLength - 1 >= Vp8lReuseMatchLength) {
                length = previousLength - 1;
                distance = previousDistance;
            } else {
                length = matcher.Find(position, 0, out distance);
            }
            lengths[position] = (ushort)length;
            distances[position] = distance;
            previousLength = length;
            previousDistance = distance;
            matcher.Insert(position);
        }
        matcher.ReleaseChains();
        // Two finished parses can be alive at once, so the chains make room for the second.
        if (bothStarts) workspace.ReleasePrevious();

        // The first code comes from the greedy parse or from coding every pixel as a literal, whichever
        // is cheaper. Starting from greedy copies on an image where they barely pay makes far copies look
        // cheap, and the parse keeps choosing them; starting from literals misses repeats that do pay.
        Vp8lTokens? greedy = null;
        bool startGreedy = !literalsPay;
        if (startGreedy) {
            greedy = new Vp8lTokens(workspace.TakeTokens(Vp8lTokenCapacity(count)), width);
            for (int position = 0; position < count;) {
                int length = lengths[position];
                if (length >= 3) {
                    greedy.AddCopy(length, matcher.DistanceCode(distances[position]));
                    position += length;
                } else {
                    greedy.AddLiteral(pixels[position++]);
                }
            }
        }
        if (startGreedy && !bothStarts) {
            SelectVp8lCacheBits(greedy, pixels, maximumCacheBits, workspace, cancellationToken, out double greedyBits, onlyLargest: true);
            if (!LiteralsTakeAtLeast(greedyBits, pixels)) {
                SelectVp8lCacheBits(null, pixels, maximumCacheBits, workspace, cancellationToken, out double literalBits, onlyLargest: true);
                startGreedy = greedyBits <= literalBits;
            }
        }
        Vp8lTokens? best = null;
        double bestBits = double.MaxValue;
        cacheBits = 0;
        Vp8lTokens?[] starts = bothStarts ? new[] { greedy, null } : new[] { startGreedy ? greedy : null };
        if (starts[0] == null) workspace.Return(greedy);
        greedy = null;
        for (int startIndex = 0; startIndex < starts.Length; startIndex++) {
            Vp8lTokens? start = starts[startIndex];
            starts[startIndex] = null;
            Vp8lTokens? tokens = start;
            // Refitting pays when the first code came from greedy copies; a literal start is already close.
            int startPasses = start == null && !bothStarts ? 1 : passes;
            int passCacheBits = 0;
            for (int pass = 0; pass < startPasses; pass++) {
                passCacheBits = fixedCacheBits ?? SelectVp8lCacheBits(tokens, pixels, maximumCacheBits, workspace, cancellationToken, out _);
                Vp8lEntropyPlan plan = CreateVp8lSingleGroupPlan(tokens, pixels, passCacheBits, cancellationToken);
                var model = new Vp8lCostModel(plan.Groups[0]);
                // The previous parse is no longer needed once its code is fitted.
                workspace.Return(tokens);
                tokens = null;
                start = null;
                tokens = TraceVp8lCheapestParse(pixels, width, lengths, distances, matcher, passCacheBits, model, workspace,
                    cancellationToken);
            }
            // The last parse was costed for this cache size, so the stream keeps it.
            if (!bothStarts) {
                cacheBits = passCacheBits;
                return tokens!;
            }
            int finalBits = SelectVp8lCacheBits(tokens, pixels, maximumCacheBits, workspace, cancellationToken, out double bits);
            if (bits < bestBits) {
                bestBits = bits;
                workspace.Return(best);
                best = tokens;
                cacheBits = fixedCacheBits ?? finalBits;
            } else {
                workspace.Return(tokens);
            }
        }
        return best!;
    }

    private static Vp8lTokens TraceVp8lCheapestParse(uint[] pixels, int width, ushort[] lengths, int[] distances, Vp8lMatcher matcher,
        int cacheBits, Vp8lCostModel model, Vp8lWorkspace workspace, CancellationToken cancellationToken) {
        int count = pixels.Length;
        // costs[i] is the cheapest way to code everything up to and including pixel i, and steps[i] the token
        // that ends there: zero for a literal, otherwise the copy length, flagged when it copies the previous
        // pixel or the row above instead of the longest match.
        double[] costs = workspace.Costs(count);
        ushort[] steps = workspace.Steps(count);
        for (int index = 0; index < count; index++) costs[index] = double.MaxValue;
        uint[] cache = cacheBits == 0 ? Array.Empty<uint>() : new uint[1 << cacheBits];
        int shift = 32 - cacheBits;
        float[] lengthCosts = model.LengthCosts;
        int previousLength = 0, previousDistance = 0;
        uint previousColor = 0;
        double distanceCost = 0, cost = 0, literal = 0;
        // The longest match is often far away and its distance takes many bits, so shorter copies from the two
        // cheapest distances compete with it. Each is measured once and holds up to its end.
        double leftCost = model.DistanceCost(matcher.DistanceCode(1)), rowCost = model.DistanceCost(matcher.DistanceCode(width));
        int leftEnd = 0, rowEnd = 0;
        for (int position = 0; position < count; position++) {
            if ((position & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            uint color = pixels[position];
            if (color != previousColor || position < 2) {
                previousColor = color;
                if (cacheBits != 0) {
                    int slot = (int)((0x1E35A7BDU * color) >> shift);
                    literal = cache[slot] == color ? model.CacheCost(slot) : model.LiteralCost(color);
                    cache[slot] = color;
                } else {
                    literal = model.LiteralCost(color);
                }
            } else if (cacheBits != 0 && color != pixels[position - 2]) {
                // The second pixel of a run is the first that finds its color in the cache; the rest cost the same.
                literal = model.CacheCost((int)((0x1E35A7BDU * color) >> shift));
            }
            // The cheapest way past this pixel becomes final here, and stays in a register for the next one.
            double next = costs[position];
            if (cost + literal < next) {
                next = cost + literal;
                steps[position] = 0;
            }
            int length = lengths[position];
            if (length != 0) {
                // Neighbouring pixels mostly match at the same distance.
                int distance = distances[position];
                // Inside a long match carried over from the previous pixel, shorter copies were tried already.
                bool carried = length >= Vp8lReuseMatchLength && previousLength == length + 1 && previousDistance == distance;
                if (distance != previousDistance) {
                    previousDistance = distance;
                    distanceCost = model.DistanceCost(matcher.DistanceCode(distance));
                }
                double copy = cost + distanceCost;
                if (!carried) {
                    double single = copy + lengthCosts[1];
                    if (single < next) {
                        next = single;
                        steps[position] = 1;
                    }
                    int shortest = Math.Min(length - 1, Vp8lParseShortLengths);
                    for (int candidate = 2; candidate <= shortest; candidate++) {
                        double total = copy + lengthCosts[candidate];
                        int end = position + candidate - 1;
                        if (total < costs[end]) {
                            costs[end] = total;
                            steps[end] = (ushort)candidate;
                        }
                    }
                }
                if (length > 1) {
                    double total = copy + lengthCosts[length];
                    int end = position + length - 1;
                    if (total < costs[end]) {
                        costs[end] = total;
                        steps[end] = (ushort)length;
                    }
                }
            }
            previousLength = length;
            // A longest match at a cheap distance leaves nothing for a shorter one to gain.
            if (position > 0 && (length == 0 || distances[position] != 1 && distances[position] != width)) {
                bool carriedLeft = leftEnd > position;
                if (carriedLeft || color == pixels[position - 1]) {
                    if (!carriedLeft) leftEnd = position + matcher.MatchLengthAt(position, 1);
                    TryNear(costs, steps, lengthCosts, position, leftEnd - position, carriedLeft, cost + leftCost, Vp8lStepFromLeft, ref next);
                }
                bool carriedRow = rowEnd > position;
                if (carriedRow || position >= width && color == pixels[position - width]) {
                    if (!carriedRow) rowEnd = position + matcher.MatchLengthAt(position, width);
                    TryNear(costs, steps, lengthCosts, position, rowEnd - position, carriedRow, cost + rowCost, Vp8lStepFromRow, ref next);
                }
            }
            costs[position] = cost = next;
        }

        int tokenCount = 0;
        for (int end = count; end > 0; tokenCount++) end -= Math.Max(steps[end - 1] & Vp8lStepLength, 1);
        // The path is walked from the end, so tokens are written back to front.
        ulong[] items = workspace.TakeTokens(tokenCount);
        int written = tokenCount;
        for (int end = count; end > 0;) {
            int step = steps[end - 1];
            if (step == 0) {
                items[--written] = Vp8lTokens.Literal(pixels[end - 1]);
                end--;
            } else {
                int length = step & Vp8lStepLength, start = end - length;
                int distance = (step & Vp8lStepFromLeft) != 0 ? 1 : (step & Vp8lStepFromRow) != 0 ? width : distances[start];
                items[--written] = Vp8lTokens.Copy(length, matcher.DistanceCode(distance));
                end = start;
            }
        }
        return new Vp8lTokens(items, width, tokenCount);
    }

    /// <summary>Offers copies of one cheap distance to the shortest path; shorter ones were offered where a carried match began.</summary>
    private static void TryNear(double[] costs, ushort[] steps, float[] lengthCosts, int position, int length, bool carried,
        double copy, ushort source, ref double next) {
        length = Math.Min(length, Vp8lMaximumCopyLength);
        double single = copy + lengthCosts[1];
        if (single < next) {
            next = single;
            steps[position] = (ushort)(1 | source);
        }
        if (!carried) {
            int shortest = Math.Min(length - 1, Vp8lParseShortLengths);
            for (int candidate = 2; candidate <= shortest; candidate++) Offer(candidate);
        }
        if (length > 1) Offer(length);

        void Offer(int candidate) {
            double total = copy + lengthCosts[candidate];
            int end = position + candidate - 1;
            if (total < costs[end]) {
                costs[end] = total;
                steps[end] = (ushort)(candidate | source);
            }
        }
    }

    /// <summary>Bits per symbol under one histogram; unseen symbols cost more than any seen one.</summary>
    private sealed class Vp8lCostModel {
        private readonly float[] _green;
        private readonly float[] _red;
        private readonly float[] _blue;
        private readonly float[] _alpha;
        private readonly float[] _distance;
        private readonly float[] _length;

        internal Vp8lCostModel(Vp8lHistogram histogram) {
            _green = CreateCosts(histogram.Green);
            _red = CreateCosts(histogram.Red);
            _blue = CreateCosts(histogram.Blue);
            _alpha = CreateCosts(histogram.Alpha);
            _distance = CreateCosts(histogram.Distance);
            _length = new float[Vp8lMaximumCopyLength + 1];
            for (int length = 1; length <= Vp8lMaximumCopyLength; length++) {
                GetVp8lPrefix(length, Vp8lLengthPrefixCount, out int prefix, out int extra, out _);
                _length[length] = _green[256 + prefix] + extra;
            }
        }

        internal double LiteralCost(uint color) =>
            _green[(color >> 8) & 255] + _red[(color >> 16) & 255] + _blue[color & 255] + _alpha[color >> 24];

        internal double CacheCost(int slot) => _green[256 + Vp8lLengthPrefixCount + slot];

        /// <summary>Gets the bits of each copy length, its extra bits included.</summary>
        internal float[] LengthCosts => _length;

        internal double DistanceCost(int distanceCode) {
            GetVp8lPrefix(distanceCode, Vp8lDistancePrefixCount, out int prefix, out int extra, out _);
            return _distance[prefix] + extra;
        }

        private static float[] CreateCosts(int[] counts) {
            long total = 0;
            foreach (int count in counts) total += count;
            var costs = new float[counts.Length];
            double unseen = Log2(total + 2) + 2;
            for (int symbol = 0; symbol < counts.Length; symbol++) {
                costs[symbol] = counts[symbol] == 0 ? (float)unseen : (float)Log2((double)total / counts[symbol]);
            }
            return costs;
        }
    }
}
