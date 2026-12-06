namespace OfficeIMO.Archives.SevenZip;

internal sealed partial class LzmaArchiveEncoder {
    // Kind -1 is a literal, 0 through 3 reuse a distance, and 4 introduces a distance.
    private readonly record struct Token(int Length, int Kind, int Distance);
    private readonly record struct ParseNode(int Cost, ModelState State, Token Step);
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
        Token[] steps = _steps!;
        for (int context = 0; context < 4; context++) {
            for (int length = 2; length <= MaximumMatch; length++) {
                int slot = LengthPriceSlot(context, length);
                _pricesForNewLength[slot] = _newLength.Price(context, length);
                _pricesForRepeatLength[slot] = _repeatLength.Price(context, length);
            }
        }
        paths[0] = new ParseNode(0, _model, default);
        for (int i = 1; i <= count; i++) paths[i] = new ParseNode(int.MaxValue, default, default);
        for (int index = 0; index < count; index++) {
            int position = start + index;
            int maximum = Math.Min(MaximumMatch, count - index);
            ParseNode node = paths[index];
            ModelState model = node.State;
            int context = (position - 1) & 3;
            int stateIndex = model.State * PositionContexts + context;
            int baseIndex = model.State * 4;
            int matchPrice = node.Cost + BitCost(_matches, stateIndex, 1);
            Offer(paths, index, node.Cost + BitCost(_matches, stateIndex, 0) + PriceLiteral(position, model),
                model, new Token(1, -1, 0));

            Match match = _finder.Search(position, maximum);
            if (match.Length >= 2) {
                int normal = matchPrice + BitCost(_repeats, baseIndex, 0);
                int distancePrice = 0;
                for (int length = 2; length <= match.Length; length++) {
                    if (length <= 5) distancePrice = PriceDistance(length, (uint)match.Distance);
                    int price = normal + _pricesForNewLength[LengthPriceSlot(context, length)] + distancePrice;
                    Offer(paths, index, price, model, new Token(length, 4, match.Distance));
                }
            }

            int repeat = matchPrice + BitCost(_repeats, baseIndex, 1);
            for (int kind = 0; kind < 4; kind++) {
                int distance = model.Distance(kind);
                if (kind > 0 && (distance == model.First || kind > 1 && distance == model.Second
                    || kind > 2 && distance == model.Third)) continue;
                int length = _finder.RepeatLength(position, distance, maximum);
                if (length == 0) continue;
                int price = repeat + BitCost(_repeats, baseIndex + 1, kind == 0 ? 0 : 1);
                if (kind == 0) {
                    Offer(paths, index, price + BitCost(_shortRepeats, stateIndex, 0), model, new Token(1, 0, 0));
                    price += BitCost(_shortRepeats, stateIndex, 1);
                } else {
                    price += BitCost(_repeats, baseIndex + 2, kind == 1 ? 0 : 1);
                    if (kind > 1) price += BitCost(_repeats, baseIndex + 3, kind - 2);
                }
                for (int size = 2; size <= length; size++)
                    Offer(paths, index, price + _pricesForRepeatLength[LengthPriceSlot(context, size)], model, new Token(size, kind, 0));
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

    private static void Offer(ParseNode[] paths, int start, int price, ModelState model, Token step) {
        int end = start + step.Length;
        if (price < paths[end].Cost) paths[end] = new ParseNode(price, model.After(step), step);
    }

    private int PriceLiteral(int position, ModelState model) {
        byte[] bytes = _finder.Bytes;
        int offset = ((position == 1 ? 0 : bytes[position - 1]) >> 5) * LiteralModelSize;
        bool matched = model.State >= 7;
        int neighbour = matched ? bytes[position - model.First - 1] : 0;
        int value = bytes[position];
        int node = 1;
        int cost = 0;
        for (int shift = 7; shift >= 0; shift--) {
            int bit = (value >> shift) & 1;
            int expected = (neighbour >> shift) & 1;
            int branch = matched ? (expected + 1) * 256 : 0;
            cost += BitCost(_literals, offset + branch + node, bit);
            node = 2 * node + bit;
            matched &= expected == bit;
        }
        return cost;
    }

    private int PriceDistance(int length, uint distance) {
        int slot = DistanceSlot(distance, out int bits);
        int cost = TreeCost(_distanceSlots, Math.Min(3, length - 2) * 64, 6, slot);
        if (slot < 4) return cost;
        int basis = (2 + slot % 2) << bits;
        int suffix = (int)distance - basis;
        return slot < 14
            ? cost + TreeCost(_smallDistances, basis - slot, bits, suffix, reversed: true)
            : cost + (bits - 4) * 16 + TreeCost(_alignment, 0, 4, suffix & 15, reversed: true);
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

    private static int BitCost(ushort[] model, int index, int bit) =>
        Prices[bit == 0 ? model[index] : 2048 - model[index]];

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

        internal int Price(int context, int length) {
            if (length < 10)
                return BitCost(_choice, 0, 0) + TreeCost(_position, context * 8, 3, length - 2);
            int price = BitCost(_choice, 0, 1);
            return length < 18
                ? price + BitCost(_choice, 1, 0) + TreeCost(_position, (PositionContexts + context) * 8, 3, length - 10)
                : price + BitCost(_choice, 1, 1) + TreeCost(_long, 0, 8, length - 18);
        }
    }
}
