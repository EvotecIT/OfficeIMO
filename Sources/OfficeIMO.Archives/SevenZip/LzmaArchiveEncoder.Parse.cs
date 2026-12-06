namespace OfficeIMO.Archives.SevenZip;

internal sealed partial class LzmaArchiveEncoder {
    // Kind -1 is a literal, 0 through 3 reuse a distance, and 4 introduces a distance.
    private readonly record struct Token(int Length, int Kind, int Distance);
    // The cheapest known way to reach a position: its cost and the last step. The model state there is derived from
    // the step's start when the parse reaches the position, rather than on every offer.
    private readonly record struct ParseNode(int Cost, Token Step);
    private readonly int[] _pricesForNewLength = new int[4 * (MaximumMatch + 1)];
    private readonly int[] _pricesForRepeatLength = new int[4 * (MaximumMatch + 1)];

    private readonly record struct ModelState(int State, int First, int Second, int Third, int Fourth) {
        internal int Distance(int index) => index switch {
            0 => First,
            1 => Second,
            2 => Third,
            _ => Fourth
        };

        internal ModelState After(Token token) {
            if (token.Kind < 0) return this with { State = State < 4 ? 0 : State - (State < 10 ? 3 : 6) };
            if (token.Kind == 4) return new(State < 7 ? 7 : 10, token.Distance, First, Second, Third);
            int next = State < 7 ? token.Length == 1 ? 9 : 8 : 11;
            return token.Kind switch {
                0 => this with { State = next },
                1 => new(next, Second, First, Third, Fourth),
                2 => new(next, Third, First, Second, Fourth),
                _ => new(next, Fourth, First, Second, Third)
            };
        }
    }

    /// <summary>Finds a minimum-cost path through a bounded lookahead using the live range model as a cost snapshot.
    /// Each position retains its cheapest path and that path's four repeat distances.</summary>
    private int WriteOptimal(LzmaRangeEncoder coder, int start, int count) {
        ParseNode[] paths = _paths!;
        ModelState[] states = _states!;
        Token[] steps = _steps!;
        _newLength.Fill(_pricesForNewLength);
        _repeatLength.Fill(_pricesForRepeatLength);
        PriceDistances();
        paths[0] = new ParseNode(0, default);
        states[0] = _model;
        for (int i = 1; i <= count; i++) paths[i] = new ParseNode(int.MaxValue, default);
        for (int index = 0; index < count; index++) {
            int position = start + index;
            int maximum = Math.Min(MaximumMatch, count - index);
            ParseNode node = paths[index];
            if (index > 0) states[index] = states[index - node.Step.Length].After(node.Step);
            ModelState model = states[index];
            int context = (position - 1) & 3;
            int stateIndex = model.State * PositionContexts + context;
            int baseIndex = model.State * 4;
            int matchPrice = node.Cost + BitCost(_matches, stateIndex, 1);
            Offer(paths, index, node.Cost + BitCost(_matches, stateIndex, 0) + PriceLiteral(position, model), new Token(1, -1, 0));

            Match match = _finder.Search(position, maximum);
            if (match.Length >= _nice) {
                // A long match is almost always worth taking whole, and the positions it covers needn't be priced.
                int price = matchPrice + BitCost(_repeats, baseIndex, 0)
                    + _pricesForNewLength[LengthPriceSlot(context, match.Length)] + PriceDistance(match.Length, (uint)match.Distance);
                paths[index + match.Length] = new ParseNode(price, new Token(match.Length, 4, match.Distance));
                count = index + match.Length;
                break;
            }

            int repeat = matchPrice + BitCost(_repeats, baseIndex, 1);
            int longestRepeat = 0;
            for (int kind = 0; kind < 4; kind++) {
                int distance = model.Distance(kind);
                if (kind > 0 && (distance == model.First || kind > 1 && distance == model.Second
                    || kind > 2 && distance == model.Third)) continue;
                int length = _finder.RepeatLength(position, distance, maximum, kind == 0);
                if (length == 0) continue;
                longestRepeat = Math.Max(longestRepeat, length);
                int price = repeat + BitCost(_repeats, baseIndex + 1, kind == 0 ? 0 : 1);
                if (kind == 0) {
                    Offer(paths, index, price + BitCost(_shortRepeats, stateIndex, 0), new Token(1, 0, 0));
                    price += BitCost(_shortRepeats, stateIndex, 1);
                } else {
                    price += BitCost(_repeats, baseIndex + 2, kind == 1 ? 0 : 1);
                    if (kind > 1) price += BitCost(_repeats, baseIndex + 3, kind - 2);
                }
                for (int size = 2; size <= length; size++)
                    Offer(paths, index, price + _pricesForRepeatLength[LengthPriceSlot(context, size)], new Token(size, kind, 0));
            }

            // A new distance costs more than a repeated one, so it is only worth offering for longer lengths.
            if (match.Length > longestRepeat && match.Length >= 2) {
                int normal = matchPrice + BitCost(_repeats, baseIndex, 0);
                int length = Math.Max(_shortestMatch, longestRepeat + 1);
                ReadOnlySpan<int> pairLengths = _finder.PairLengths;
                ReadOnlySpan<int> pairDistances = _finder.PairDistances;
                for (int pair = 0, pairs = _finder.PairCount; pair < pairs; pair++) {
                    uint distance = (uint)pairDistances[pair];
                    int longest = pairLengths[pair];
                    int distancePrice = PriceDistance(5, distance);
                    for (; length <= longest; length++) {
                        int price = normal + _pricesForNewLength[LengthPriceSlot(context, length)]
                            + (length < 5 ? PriceDistance(length, distance) : distancePrice);
                        Offer(paths, index, price, new Token(length, 4, (int)distance));
                    }
                }
            }
        }

        int used = 0;
        for (int index = count; index > 0;) {
            Token step = paths[index].Step;
            steps[used++] = step;
            index -= step.Length;
        }

        int at = start;
        while (used > 0) {
            Token step = steps[--used];
            WriteToken(coder, at, step);
            at += step.Length;
        }
        return count;
    }

    private static int LengthPriceSlot(int context, int length) => context * (MaximumMatch + 1) + length;

    private static void Offer(ParseNode[] paths, int start, int price, Token step) {
        int end = start + step.Length;
        if (price < paths[end].Cost) paths[end] = new ParseNode(price, step);
    }

    private int PriceLiteral(int position, ModelState model) {
        byte[] bytes = _finder.Bytes;
        int offset = ((position == 1 ? 0 : bytes[position - 1]) >> 5) * LiteralModelSize;
        int value = bytes[position] | 0x100;
        int cost = 0;
        int shift = 7;
        if (model.State >= 7) {
            int neighbour = bytes[position - model.First - 1];
            for (; shift >= 0; shift--) {
                int bit = (value >> shift) & 1;
                int expected = (neighbour >> shift) & 1;
                cost += BitCost(_literals, offset + (expected + 1) * 256 + (value >> (shift + 1)), bit);
                if (expected != bit) {
                    shift--;
                    break;
                }
            }
        }
        for (; shift >= 0; shift--)
            cost += BitCost(_literals, offset + (value >> (shift + 1)), (value >> shift) & 1);
        return cost;
    }

    private const int FullDistances = 128;
    private const int DistanceSlots = 64;
    private readonly int[] _distanceSlotPrices = new int[4 * DistanceSlots];
    private readonly int[] _fullDistancePrices = new int[4 * FullDistances];
    private readonly int[] _alignmentPrices = new int[16];

    /// <summary>Snapshots the distance prices for one parse window, so each offer is a table lookup.</summary>
    private void PriceDistances() {
        Span<int> tree = stackalloc int[2 * DistanceSlots];
        for (int state = 0; state < 4; state++) {
            Walk(_distanceSlots, state * 64, 6, tree);
            for (int slot = 0; slot < DistanceSlots; slot++) _distanceSlotPrices[state * DistanceSlots + slot] = tree[DistanceSlots + slot];
            for (int distance = 0; distance < FullDistances; distance++) {
                int slot = DistanceSlot((uint)distance, out int bits);
                int cost = _distanceSlotPrices[state * DistanceSlots + slot];
                if (slot >= 4) {
                    int basis = (2 + slot % 2) << bits;
                    cost += TreeCost(_smallDistances, basis - slot, bits, distance - basis, reversed: true);
                }
                _fullDistancePrices[state * FullDistances + distance] = cost;
            }
        }
        for (int suffix = 0; suffix < 16; suffix++) _alignmentPrices[suffix] = TreeCost(_alignment, 0, 4, suffix, reversed: true);
    }

    private int PriceDistance(int length, uint distance) {
        int state = Math.Min(3, length - 2);
        if (distance < FullDistances) return _fullDistancePrices[state * FullDistances + (int)distance];
        int slot = DistanceSlot(distance, out int bits);
        return _distanceSlotPrices[state * DistanceSlots + slot] + (bits - 4) * 16 + _alignmentPrices[distance & 15];
    }

    private static readonly byte[] Prices = BuildPrices();

    private static byte[] BuildPrices() {
        var table = new byte[2048];
        for (int p = 1; p < table.Length; p++) {
            int scaled = p;
            int cost = 0;
            while (scaled < 1024) {
                scaled <<= 1;
                cost += 16;
            }
            table[p] = (byte)(cost + (2048 - scaled + 32) / 64);
        }
        return table;
    }

    // For a one bit the price is that of 2048 - weight, which is (weight ^ 2047) + 1.
    private static int BitCost(ushort[] model, int index, int bit) =>
        Prices[(model[index] ^ (-bit & 2047)) + bit];

    /// <summary>Prices every leaf of a bit tree: leaf <c>v</c> ends at <c>tree[(1 &lt;&lt; width) + v]</c>.</summary>
    private static void Walk(ushort[] model, int offset, int width, Span<int> tree) {
        tree[1] = 0;
        for (int node = 1; node < 1 << width; node++) {
            int price = tree[node];
            tree[2 * node] = price + BitCost(model, offset + node, 0);
            tree[2 * node + 1] = price + BitCost(model, offset + node, 1);
        }
    }

    private static int TreeCost(ushort[] model, int offset, int width, int value, bool reversed = false) {
        int node = 1;
        int price = 0;
        for (int i = 0; i < width; i++) {
            int bit = (value >> (reversed ? i : width - 1 - i)) & 1;
            price += BitCost(model, offset + node, bit);
            node = 2 * node + bit;
        }
        return price;
    }

    private sealed class LengthModel {
        private readonly ushort[] _choice = new ushort[2];
        private readonly ushort[] _position = new ushort[2 * PositionContexts * 8];
        private readonly ushort[] _long = new ushort[256];

        internal void Reset() {
            Center(_choice);
            Center(_position);
            Center(_long);
        }

        internal void Write(LzmaRangeEncoder coder, int context, int length) {
            coder.Bit(_choice, 0, length < 10 ? 0 : 1);
            if (length < 10) {
                coder.Tree(_position, context * 8, 3, length - 2);
            } else {
                coder.Bit(_choice, 1, length < 18 ? 0 : 1);
                if (length < 18) coder.Tree(_position, (PositionContexts + context) * 8, 3, length - 10);
                else coder.Tree(_long, 0, 8, length - 18);
            }
        }

        /// <summary>Prices every length for every position context, walking each tree once.</summary>
        internal void Fill(int[] prices) {
            Span<int> longTree = stackalloc int[512];
            Span<int> tree = stackalloc int[16];
            Walk(_long, 0, 8, longTree);
            int low = BitCost(_choice, 0, 0);
            int high = BitCost(_choice, 0, 1);
            int middle = high + BitCost(_choice, 1, 0);
            int far = high + BitCost(_choice, 1, 1);
            for (int context = 0; context < 4; context++) {
                int offset = context * (MaximumMatch + 1);
                for (int length = 18; length <= MaximumMatch; length++) prices[offset + length] = far + longTree[256 + length - 18];
                Walk(_position, context * 8, 3, tree);
                for (int i = 0; i < 8; i++) prices[offset + 2 + i] = low + tree[8 + i];
                Walk(_position, (PositionContexts + context) * 8, 3, tree);
                for (int i = 0; i < 8; i++) prices[offset + 10 + i] = middle + tree[8 + i];
            }
        }
    }
}
