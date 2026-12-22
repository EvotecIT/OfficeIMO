namespace OfficeIMO.Archives.SevenZip;

internal sealed partial class LzmaArchiveEncoder {
    // Kind -1 is a literal, 0 through 3 reuse a distance, and 4 introduces a distance. In the parse, AcrossLiteral is a
    // repeat of the latest distance after one literal, with the match that set that distance as its lead: records that
    // differ in a few bytes are cheap that way, although the literal alone never is.
    private readonly struct Token {
        private readonly short _length;
        private readonly short _kind;

        internal Token(int length, int kind, int distance) {
            _length = (short)length;
            _kind = (short)kind;
            Distance = distance;
        }

        internal int Length => _length;
        internal int Kind => _kind;
        internal int Distance { get; }
    }

    private const int AcrossLiteral = 5;
    private static readonly Token LiteralToken = new(1, -1, 0);

    /// <summary>What it costs in one state and position context to choose each kind of step, before its literal, length or
    /// distance.</summary>
    private struct StepPrices {
        internal int Literal, New, Short, Latest, Second, Third, Fourth;
    }

    private readonly StepPrices[] _stepPrices = new StepPrices[12 * 4];

    private void PriceSteps() {
        for (int state = 0; state < 12; state++) {
            int repeats = state * 4;
            int repeated = BitCost(_repeats, repeats, 1);
            int older = repeated + BitCost(_repeats, repeats + 1, 1);
            for (int context = 0; context < 4; context++) {
                int index = state * PositionContexts + context;
                int match = BitCost(_matches, index, 1);
                ref StepPrices prices = ref _stepPrices[repeats + context];
                prices.Literal = BitCost(_matches, index, 0);
                prices.New = match + BitCost(_repeats, repeats, 0);
                int latest = match + repeated + BitCost(_repeats, repeats + 1, 0);
                prices.Short = latest + BitCost(_shortRepeats, index, 0);
                prices.Latest = latest + BitCost(_shortRepeats, index, 1);
                prices.Second = match + older + BitCost(_repeats, repeats + 2, 0);
                int far = match + older + BitCost(_repeats, repeats + 2, 1);
                prices.Third = far + BitCost(_repeats, repeats + 3, 0);
                prices.Fourth = far + BitCost(_repeats, repeats + 3, 1);
            }
        }
    }

    private const int PricedBytes = 512;
    // The default level doesn't look for a better match right behind one of the first length, and neither searches nor
    // prices most positions inside one of the second.
    private const int ContinuedMatch = 12;
    private const int SkimmedMatch = 40;
    // Bytes left before the length and distance prices are taken again.
    private int _unpriced;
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
    /// Each position retains its cheapest path and that path's four repeat distances. Past the lookahead, the search
    /// goes on until every path goes through one position, so ending it there costs nothing.</summary>
    private int WriteOptimal(LzmaRangeEncoder coder, int start, int count) {
        Token[] paths = _paths!;
        Token[] leads = _leads!;
        int[] costs = _costs!;
        ModelState[] states = _states!;
        Token[] steps = _steps!;
        bool quick = _search == SearchKind.Prefixes;
        // Long matches end the search early, and pricing every length and distance again for a few bytes costs more than
        // slightly older prices do.
        if (_unpriced <= 0) {
            _newLength.Fill(_pricesForNewLength);
            _repeatLength.Fill(_pricesForRepeatLength);
            PriceDistances();
            _unpriced = PricedBytes;
        }
        PriceSteps();
        costs[0] = 0;
        states[0] = _model;
        int reached = 0;
        int skipFrom = -1, skipTo = 0;
        Match previous = default;
        for (int index = 0; index < count; index++) {
            if (index == skipFrom) {
                index = skipTo;
                previous = default;
            }
            if (index == reached && index >= _horizon) {
                count = index;
                break;
            }
            int position = start + index;
            int maximum = Math.Min(MaximumMatch, count - index);
            int cost = costs[index];
            if (index > 0) {
                Token taken = paths[index];
                if (taken.Kind == AcrossLiteral) {
                    Token lead = leads[index];
                    ModelState state = states[index - taken.Length - 1 - lead.Length];
                    if (lead.Length != 0) state = state.After(lead);
                    states[index] = state.After(LiteralToken).After(new Token(taken.Length, 0, 0));
                } else states[index] = states[index - taken.Length].After(taken);
            }
            ModelState model = states[index];
            int context = (position - 1) & 3;
            ref readonly StepPrices prices = ref _stepPrices[model.State * 4 + context];
            Reach(index + 1, ref reached);
            Offer(index, cost + prices.Literal + PriceLiteral(position, model), LiteralToken);
            if (!quick) OfferAcrossLiteral(index, count, position, cost, model, default, ref reached);

            Match match;
            if (quick && previous.Length > ContinuedMatch) {
                match = _finder.Continue(position, previous.Length - 1, previous.Distance);
                previous = default;
            } else previous = match = _finder.Search(position, maximum);
            int longestRepeat = 0;
            Token repeated = default;
            for (int kind = 0; kind < 4; kind++) {
                int distance = model.Distance(kind);
                if (kind > 0 && (distance == model.First || kind > 1 && distance == model.Second
                    || kind > 2 && distance == model.Third)) continue;
                int length = _finder.RepeatLength(position, distance, maximum, kind == 0);
                if (length == 0) continue;
                if (kind == 0) Offer(index, cost + prices.Short, new Token(1, 0, 0));
                int price = cost + (kind == 0 ? prices.Latest : kind == 1 ? prices.Second : kind == 2 ? prices.Third : prices.Fourth);
                if (length > longestRepeat) {
                    longestRepeat = length;
                    if (length >= _nice) repeated = new Token(length, kind, 0);
                }
                Reach(index + length, ref reached);
                ReadOnlySpan<int> lengthPrices = _pricesForRepeatLength.AsSpan(LengthPriceSlot(context, 0), length + 1);
                Span<int> ends = costs.AsSpan(index, lengthPrices.Length);
                for (int size = 2; size < lengthPrices.Length; size++) {
                    int offered = price + lengthPrices[size];
                    if (offered < ends[size]) {
                        ends[size] = offered;
                        paths[index + size] = new Token(size, kind, 0);
                    }
                }
                if (length >= 2)
                    OfferAcrossLiteral(index, count, position, price + _pricesForRepeatLength[LengthPriceSlot(context, length)],
                        model, new Token(length, kind, 0), ref reached);
            }

            // A long match is almost always worth taking whole, and the positions it covers needn't be priced. A new
            // distance costs about two bytes more than a repeated one.
            if (longestRepeat >= _nice && longestRepeat + 2 >= match.Length) {
                count = index + longestRepeat;
                paths[count] = repeated;
                break;
            }
            if (match.Length >= _nice) {
                count = index + match.Length;
                paths[count] = new Token(match.Length, 4, match.Distance);
                break;
            }

            // The next position shows whether waiting for it finds a longer match, and the last ones where to end this one.
            int longest = Math.Max(longestRepeat, match.Length);
            if (quick && longest >= SkimmedMatch && index + longest - 2 > skipTo) {
                skipFrom = index + 2;
                skipTo = index + longest - 2;
            }

            // A new distance costs more than a repeated one, so it is only worth offering for longer lengths.
            if (match.Length > longestRepeat && match.Length >= 2) {
                int normal = cost + prices.New;
                int length = Math.Max(_shortestMatch, longestRepeat + 1);
                Reach(index + match.Length, ref reached);
                ReadOnlySpan<int> newPrices = _pricesForNewLength.AsSpan(LengthPriceSlot(context, 0), MaximumMatch + 1);
                ReadOnlySpan<int> pairLengths = _finder.PairLengths;
                ReadOnlySpan<int> pairDistances = _finder.PairDistances;
                for (int pair = 0, pairs = _finder.PairCount; pair < pairs; pair++) {
                    uint distance = (uint)pairDistances[pair];
                    int reach = pairLengths[pair];
                    if (length > reach) continue;
                    for (; length < 5 && length <= reach; length++)
                        Offer(index, normal + newPrices[length] + PriceDistance(length, distance), new Token(length, 4, (int)distance));
                    int priced = normal + PriceDistance(reach, distance);
                    ReadOnlySpan<int> lengthPrices = newPrices.Slice(0, reach + 1);
                    Span<int> ends = costs.AsSpan(index, lengthPrices.Length);
                    for (; length < lengthPrices.Length; length++) {
                        int offered = priced + lengthPrices[length];
                        if (offered < ends[length]) {
                            ends[length] = offered;
                            paths[index + length] = new Token(length, 4, (int)distance);
                        }
                    }
                    OfferAcrossLiteral(index, count, position, priced + newPrices[reach], model, new Token(reach, 4, (int)distance), ref reached);
                }
            }
        }

        int used = 0;
        for (int index = count; index > 0;) {
            Token taken = paths[index];
            index -= taken.Length;
            if (taken.Kind == AcrossLiteral) {
                steps[used++] = new Token(taken.Length, 0, 0);
                steps[used++] = LiteralToken;
                Token lead = leads[index + taken.Length];
                if (lead.Length != 0) steps[used++] = lead;
                index -= 1 + lead.Length;
            } else steps[used++] = taken;
        }

        int at = start;
        while (used > 0) {
            Token step = steps[--used];
            WriteToken(coder, at, step);
            at += step.Length;
        }
        _unpriced -= count;
        return count;
    }

    private static int LengthPriceSlot(int context, int length) => context * (MaximumMatch + 1) + length;

    /// <summary>Marks positions up to <paramref name="end"/> as not reached yet.</summary>
    private void Reach(int end, ref int reached) {
        while (reached < end) _costs![++reached] = int.MaxValue;
    }

    private void Offer(int start, int price, Token step) {
        int end = start + step.Length;
        if (price >= _costs![end]) return;
        _costs[end] = price;
        _paths![end] = step;
    }

    /// <summary>Offers <paramref name="lead"/>, or nothing, then one literal and a repeat of the latest distance after it.
    /// <paramref name="cost"/> already covers the lead.</summary>
    private void OfferAcrossLiteral(int index, int count, int position, int cost, ModelState model, Token lead, ref int reached) {
        int skipped = lead.Length + 1;
        int maximum = Math.Min(MaximumMatch, count - index - skipped);
        if (maximum < 2) return;
        int distance = lead.Length == 0 || lead.Kind == 0 ? model.First : lead.Kind == 4 ? lead.Distance : model.Distance(lead.Kind);
        int next = position + skipped;
        int length = _finder.RepeatLength(next, distance, maximum, latest: false);
        if (length < 2) return;
        if (lead.Length != 0) model = model.After(lead);
        int context = (next - 2) & 3;
        cost += _stepPrices[model.State * 4 + context].Literal + PriceLiteral(next - 1, model);
        model = model.After(LiteralToken);
        context = (next - 1) & 3;
        cost += _stepPrices[model.State * 4 + context].Latest + _pricesForRepeatLength[LengthPriceSlot(context, length)];
        int end = index + skipped + length;
        Reach(end, ref reached);
        if (cost >= _costs![end]) return;
        _costs[end] = cost;
        _paths![end] = new Token(length, AcrossLiteral, 0);
        _leads![end] = lead;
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
