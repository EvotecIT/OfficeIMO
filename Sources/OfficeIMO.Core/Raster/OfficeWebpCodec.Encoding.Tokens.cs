namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    // Distance codes end at prefix 39 (1,048,576), so a copy reaches at most this far back.
    private const int Vp8lMaximumCopyDistance = (1 << 20) - 120;
    private const int Vp8lMaximumCopyLength = 4096;
    private const int Vp8lMaximumMatchHashBits = 18;

    /// <summary>
    /// The LZ77 parse of one image: literals and copies in stream order. Cache indices are not stored;
    /// they depend on the cache size, so every pass that needs them replays the pixels.
    /// </summary>
    private sealed class Vp8lTokens {
        private const ulong CopyFlag = 1UL << 63;
        private readonly int _width;
        private ulong[] _items;

        // Takes ownership of the array, whose first tokens are already in stream order.
        internal Vp8lTokens(ulong[] items, int width, int count = 0) {
            _items = items;
            _width = width;
            Count = count;
        }

        internal static ulong Literal(uint color) => color;

        internal static ulong Copy(int length, int distanceCode) => CopyFlag | (ulong)length << 32 | (uint)distanceCode;

        internal int Count { get; private set; }

        // Gives the array back; the tokens must not be used afterwards.
        internal ulong[] Release() {
            ulong[] items = _items;
            _items = Array.Empty<ulong>();
            Count = 0;
            return items;
        }

        internal void AddLiteral(uint color) => Add(Literal(color));

        internal void AddCopy(int length, int distanceCode) => Add(Copy(length, distanceCode));

        internal static bool IsCopy(ulong token) => (token & CopyFlag) != 0;

        internal static uint Color(ulong token) => (uint)token;

        internal static int Length(ulong token) => IsCopy(token) ? (int)(token >> 32) & 0x1FFF : 1;

        internal static int DistanceCode(ulong token) => (int)(uint)token;

        internal ulong this[int index] => _items[index];

        /// <summary>
        /// The pixels of a copy that decide what the colour cache holds after it. A copy longer than its distance
        /// repeats one period, so its last period leaves the same colours behind as all of it.
        /// </summary>
        internal int CachedLength(ulong token) => Math.Min(Length(token), Math.Max(1, MapVp8lDistance(DistanceCode(token), _width)));

        private void Add(ulong token) {
            if (Count == _items.Length) {
                var grown = new ulong[checked(_items.Length * 2)];
                Array.Copy(_items, grown, Count);
                _items = grown;
            }
            _items[Count++] = token;
        }
    }

    /// <summary>Hash chains over the whole copy window, plus the two distances that cost least to code.</summary>
    private sealed class Vp8lMatcher {
        private int[] _heads;
        private readonly int _hashShift;
        private readonly uint[] _pixels;
        private int[] _previous;
        private readonly int _width;
        private readonly int _attempts;
        private readonly int[] _planeCodes;

        internal Vp8lMatcher(uint[] pixels, int width, int attempts, Vp8lWorkspace workspace) {
            int hashBits = GetVp8lMatchHashBits(pixels.Length);
            _heads = workspace.ClearedHeads(1 << hashBits);
            _hashShift = 32 - hashBits;
            _pixels = pixels;
            _previous = workspace.Previous(pixels.Length);
            _width = width;
            _attempts = attempts;
            _planeCodes = workspace.PlaneCodes(width);
        }

        // The chains are only needed while searching; distance codes need only the plane table.
        internal void ReleaseChains() {
            _heads = Array.Empty<int>();
            _previous = Array.Empty<int>();
        }

        internal int DistanceCode(int distance) =>
            distance < _planeCodes.Length && _planeCodes[distance] != 0 ? _planeCodes[distance] : distance + 120;

        internal void Insert(int position) {
            if (position + 1 >= _pixels.Length) return;
            int hash = Hash(position);
            _previous[position] = _heads[hash];
            _heads[hash] = position + 1;
        }

        // Inserts the positions of a copy in order. Inside a run of one color every position hashes alike and
        // follows the one just inserted, so its chain head stays in a register until the hash changes.
        internal void InsertRange(int position, int count) {
            int end = Math.Min(position + count, _pixels.Length - 1);
            if (position >= end) return;
            uint[] pixels = _pixels;
            int[] heads = _heads, previous = _previous;
            int hash = Hash(position), head = heads[hash], shift = _hashShift;
            uint following = pixels[position];
            for (; position < end; position++) {
                uint color = following;
                following = pixels[position + 1];
                int next = Hash(color, following, shift);
                if (next != hash) {
                    heads[hash] = head;
                    hash = next;
                    head = heads[hash];
                }
                previous[position] = head;
                head = position + 1;
            }
            heads[hash] = head;
        }

        /// <summary>
        /// Finds the longest match, trying the two cheapest distances and then the chain. Chain candidates must reach
        /// past <paramref name="minimum"/> pixels to count.
        /// </summary>
        internal int Find(int position, int minimum, out int distance) {
            uint[] pixels = _pixels;
            distance = 0;
            int maximum = Math.Min(Vp8lMaximumCopyLength, pixels.Length - position);
            if (maximum < 2) return 0;
            int best = 0;
            // Repeating the previous pixel or row codes in a handful of bits.
            if (position >= 1) Try(position, 1, maximum, ref best, ref distance);
            if (_width > 1 && position >= _width) Try(position, _width, maximum, ref best, ref distance);
            int known = Math.Max(best, minimum);
            if (known >= maximum) return best;
            int[] previous = _previous;
            int candidate = _heads[Hash(position)] - 1;
            int limit = Math.Max(0, position - Vp8lMaximumCopyDistance);
            uint first = pixels[position], beyond = pixels[position + known];
            for (int attempt = _attempts; attempt > 0 && candidate >= limit; attempt--) {
                // A candidate must extend the best match to be worth comparing in full.
                if (pixels[candidate + known] == beyond && pixels[candidate] == first) {
                    int length = MatchLength(candidate, position, maximum);
                    if (length > known) {
                        best = known = length;
                        distance = position - candidate;
                        if (best == maximum) break;
                        beyond = pixels[position + known];
                    }
                }
                candidate = previous[candidate] - 1;
            }
            return best;
        }

        /// <summary>How many pixels repeat those <paramref name="offset"/> earlier, without the limit on one copy.</summary>
        internal int MatchLengthAt(int position, int offset) => MatchLength(position - offset, position, _pixels.Length - position);

        private void Try(int position, int offset, int maximum, ref int best, ref int distance) {
            int length = MatchLength(position - offset, position, maximum);
            if (length > best) {
                best = length;
                distance = offset;
            }
        }

        private int MatchLength(int candidate, int position, int maximum) {
            uint[] pixels = _pixels;
            int length = 0;
#if NET8_0_OR_GREATER
            // Most candidates differ within a few pixels; only longer matches are worth a vector compare.
            int near = Math.Min(4, maximum);
            while (length < near && pixels[candidate + length] == pixels[position + length]) length++;
            if (length < near || length == maximum) return length;
            return length + pixels.AsSpan(candidate + length, maximum - length)
                .CommonPrefixLength(pixels.AsSpan(position + length, maximum - length));
#else
            while (length < maximum && pixels[candidate + length] == pixels[position + length]) length++;
            return length;
#endif
        }

        private int Hash(int position) => Hash(_pixels[position], _pixels[position + 1], _hashShift);

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        private static int Hash(uint color, uint following, int shift) {
            uint hash = unchecked(color * 0x1E35A7BDU ^ following * 0x9E3779B9U);
            return (int)(unchecked(hash * 0x85EBCA6BU) >> shift);
        }
    }

    // About one chain head per pixel, up to 2^18.
    private static int GetVp8lMatchHashBits(int pixels) {
        int bits = 8;
        while (bits < Vp8lMaximumMatchHashBits && 1 << bits < pixels) bits++;
        return bits;
    }

    // The 120 short codes name nearby (dx, dy) offsets; each distance keeps its smallest code.
    private static int[] CreateVp8lPlaneCodes(int width) {
        var codes = new int[checked(width * 8 + 16)];
        for (int code = 120; code >= 1; code--) {
            int distance = MapVp8lDistance(code, width);
            if (distance > 0 && distance < codes.Length) codes[distance] = code;
        }
        return codes;
    }

    /// <summary>Greedy parse: the longest match wherever it is at least three pixels, or two for the cheap distances.</summary>
    private static Vp8lTokens CreateVp8lTokens(uint[] pixels, int width, int attempts, Vp8lWorkspace workspace,
        CancellationToken cancellationToken) {
        var matcher = new Vp8lMatcher(pixels, width, attempts, workspace);
        var tokens = new Vp8lTokens(workspace.TakeTokens(Vp8lTokenCapacity(pixels.Length)), width);
        int position = 0, checkpoint = 0;
        while (position < pixels.Length) {
            // Copies step over many pixels at once, so the check runs whenever a boundary is passed.
            if (position >= checkpoint) {
                cancellationToken.ThrowIfCancellationRequested();
                checkpoint = position + 1024;
            }
            int length = matcher.Find(position, 2, out int distance);
            if (length >= 3 || length == 2 && (distance == 1 || distance == width)) {
                tokens.AddCopy(length, matcher.DistanceCode(distance));
                matcher.InsertRange(position, length);
                position += length;
            } else {
                tokens.AddLiteral(pixels[position]);
                matcher.Insert(position);
                position++;
            }
        }
        return tokens;
    }

    private static int Vp8lTokenCapacity(int pixels) => Math.Max(16, Math.Min(pixels, 1 << 16));

    private static void GetVp8lPrefix(
        int value,
        int prefixCount,
        out int prefix,
        out int extraBits,
        out int extraValue) {
        if (value <= 4) {
            prefix = value - 1;
            extraBits = 0;
            extraValue = 0;
            return;
        }
        // Prefix p >= 4 covers ((2 + (p & 1)) << e) + 1 onwards with e = (p - 2) >> 1 extra bits.
        int highest = 31 - CountLeadingZeros((uint)(value - 1));
        int second = ((value - 1) >> (highest - 1)) & 1;
        prefix = 2 * highest + second;
        if (prefix >= prefixCount) throw new ArgumentOutOfRangeException(nameof(value));
        extraBits = highest - 1;
        extraValue = (value - 1) & ((1 << extraBits) - 1);
    }

    private static int CountLeadingZeros(uint value) {
#if NET8_0_OR_GREATER
        return System.Numerics.BitOperations.LeadingZeroCount(value);
#else
        if (value == 0) return 32;
        int count = 0;
        while ((value & 0x80000000U) == 0) {
            value <<= 1;
            count++;
        }
        return count;
#endif
    }

    private static int CountOnes(ulong value) {
#if NET8_0_OR_GREATER
        return System.Numerics.BitOperations.PopCount(value);
#else
        value -= (value >> 1) & 0x5555555555555555UL;
        value = (value & 0x3333333333333333UL) + ((value >> 2) & 0x3333333333333333UL);
        value = (value + (value >> 4)) & 0x0F0F0F0F0F0F0F0FUL;
        return (int)(unchecked(value * 0x0101010101010101UL) >> 56);
#endif
    }

    private static int CountTrailingZeros(ulong value) {
#if NET8_0_OR_GREATER
        return System.Numerics.BitOperations.TrailingZeroCount(value);
#else
        return CountOnes(~value & unchecked(value - 1));
#endif
    }
}
