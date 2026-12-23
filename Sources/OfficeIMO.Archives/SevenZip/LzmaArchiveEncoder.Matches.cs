using System.Buffers.Binary;

namespace OfficeIMO.Archives.SevenZip;

internal sealed partial class LzmaArchiveEncoder {
    private readonly record struct Match(int Length, int Distance);

    private enum SearchKind {
        /// <summary>A bounded chain of the positions that share a four-byte prefix.</summary>
        Chain,
        /// <summary>The latest positions for a few prefix lengths.</summary>
        Prefixes,
        /// <summary>A suffix tree per four-byte prefix.</summary>
        Tree
    }

    /// <summary>Finds matches within the declared dictionary.</summary>
    private sealed partial class MatchFinder {
        private const int MaximumHashBits = 21;
        private const int MinimumHashBits = 12;
        private const int PrefixBytes = 4;
        // The bytes a position needs after it before it can be indexed.
        private readonly int _indexedBytes;
        private readonly int _window;
        private readonly int _depth;
        private readonly SearchKind _search;
        private readonly int _nice;
        private readonly int _capacity;
        private const int MaximumShortHashBits = 16;
        private const int ShortDistance = 1 << 14;
        private readonly int _chunk;
        private int _hashShift;
        private int _shortHashShift;
        private int[] _heads = Array.Empty<int>();
        // The tree is keyed on four bytes, so the latest position for each three-byte prefix is kept beside it.
        private int[] _shortHeads = Array.Empty<int>();
        // The size the content is expected to need, which growing buffers stop at first.
        private int _expected;
        // Per position, the previous one with the same hash or, in the tree, its smaller and larger child side by side.
        private int[] _links = Array.Empty<int>();
        private int _slots;
        // Content shorter than the window never wraps around the links, so they need no more slots than it has positions.
        private int _linkMask;
        private byte[] _bytes = Array.Empty<byte>();
        private int _end = 1;
        private int _nextIndex = 1;
        private readonly int[] _pairLengths = new int[MaximumMatch + 1];
        private readonly int[] _pairDistances = new int[MaximumMatch + 1];

        /// <param name="window">The dictionary size.</param>
        /// <param name="depth">The most candidates one search visits, or the size of a group of latest positions.</param>
        /// <param name="search">How candidates are kept.</param>
        /// <param name="nice">The tree orders candidates on this many bytes, so long repeats don't make every search compare them whole.</param>
        /// <param name="chunk">The largest segment appended at once.</param>
        /// <param name="expectedBytes">The most content expected, or long.MaxValue when it isn't known.</param>
        internal MatchFinder(int window, int depth, SearchKind search, int nice, int chunk, long expectedBytes) {
            _nice = nice;
            _window = window;
            _depth = depth;
            _search = search;
            _indexedBytes = search == SearchKind.Prefixes ? IndexedPrefixBytes : PrefixBytes;
            _capacity = 2 * window + chunk + 1;
            _chunk = chunk;
            Restart(expectedBytes);
        }

        /// <summary>Forgets the content and sizes the tables for the next one, reusing them where they are large enough.
        /// Matches depend on the sizes in use and not on what the arrays could hold.</summary>
        internal void Restart(long expectedBytes) {
            bool prefixes = _search == SearchKind.Prefixes;
            bool tree = _search == SearchKind.Tree;
            _end = _nextIndex = 1;
            _expected = (int)Math.Min(_capacity, Math.Min(expectedBytes, int.MaxValue - 1) + 1);
            // A short input has fewer positions than the full tables, which would mostly be cleared for nothing.
            int hashBits = MinimumHashBits;
            while (hashBits < MaximumHashBits && 1L << hashBits < 2L * _expected) hashBits++;
            // Buffers take their final size at once when it is known, and otherwise double from one chunk.
            bool known = expectedBytes != long.MaxValue;
            int links = known ? Math.Min(_window, _expected) : Math.Min(_window, _chunk);
            _linkMask = known && links < _window ? int.MaxValue : links - 1;
            _hashShift = 32 - hashBits;
            _slots = prefixes ? _window : links;
            int bytes = known ? _expected : _chunk + 1;
            if (_bytes.Length < bytes) _bytes = new byte[bytes];
            // Links are written before the heads lead to them, so they need no clearing.
            int linkCount = prefixes ? 0 : tree ? 2 * links : links;
            if (_links.Length < linkCount) _links = new int[linkCount];
            if (!prefixes) Clear(ref _heads, 1 << hashBits);
            if (tree || prefixes) {
                int shortHashBits = Math.Min(hashBits, MaximumShortHashBits);
                _shortHashShift = 32 - shortHashBits;
                Clear(ref _shortHeads, 1 << shortHashBits);
            }
            if (prefixes) {
                int mediumBits = Math.Min(hashBits, MaximumMediumHashBits);
                _mediumShift = 64 - mediumBits;
                Clear(ref _mediumHeads, 1 << mediumBits);
                int groupBits = MinimumHashBits - 2;
                while (groupBits < MaximumGroupBits && (long)_depth << groupBits < _expected) groupBits++;
                _groupShift = 64 - groupBits;
                Clear(ref _groups, _depth << groupBits);
            }
        }

        private static void Clear<T>(ref T[] table, int length) {
            if (table.Length < length) table = new T[length];
            else Array.Clear(table, 0, length);
        }

        internal byte[] Bytes => _bytes;

        /// <summary>How many matches the last search found, each longer and farther than the one before.</summary>
        internal int PairCount { get; private set; }

        internal ReadOnlySpan<int> PairLengths => _pairLengths;

        internal ReadOnlySpan<int> PairDistances => _pairDistances;

        internal int Append(byte[] input, int count) {
            if (_end + count > _capacity) {
                Buffer.BlockCopy(_bytes, _window, _bytes, 0, _end - _window);
                _end -= _window;
                _nextIndex -= _window;
                Rebase(_heads);
                Rebase(_links);
                Rebase(_shortHeads);
                RebaseEntries(_mediumHeads);
                RebaseEntries(_groups);
            }
            if (_end + count > _bytes.Length)
                Array.Resize(ref _bytes, Math.Min(_end + count <= _expected ? _expected : _capacity, Math.Max(_bytes.Length * 2, _end + count)));
            if (_end + count > _slots && _slots < _window) {
                int length = 1 << MinimumHashBits;
                while (length < _window && (length <= _slots || length < _end + count)) length *= 2;
                Array.Resize(ref _links, _search == SearchKind.Tree ? 2 * length : length);
                _slots = length;
                _linkMask = length - 1;
            }
            int start = _end;
            Buffer.BlockCopy(input, 0, _bytes, start, count);
            _end += count;
            IndexUntil(start);
            return start;
        }

        internal void Reset() {
            _end = _nextIndex = 1;
            Array.Clear(_heads, 0, _heads.Length);
            Array.Clear(_shortHeads, 0, _shortHeads.Length);
            Array.Clear(_mediumHeads, 0, _mediumHeads.Length);
            Array.Clear(_groups, 0, _groups.Length);
        }

        private void Rebase(int[] positions) {
            for (int i = 0; i < positions.Length; i++) positions[i] = Math.Max(0, positions[i] - _window);
        }

        internal void IndexUntil(int end) {
            while (_nextIndex < end && _nextIndex + _indexedBytes <= _end) {
                if (_search == SearchKind.Tree) InsertTree(_nextIndex, 0);
                else if (_search == SearchKind.Prefixes) InsertPrefixes(_nextIndex);
                else InsertChain(_nextIndex);
            }
        }

        internal void IndexPeriodic(int end, int period) {
            // Keep each phase near both ends. The trailing positions are indexed once their full
            // prefixes are available in the next chunk.
            int last = end - _indexedBytes + 1;
            IndexUntil(Math.Min(last, _nextIndex + period));
            _nextIndex = Math.Max(_nextIndex, last - period);
            IndexUntil(last);
        }

        internal Match Search(int position, int maximum) {
            IndexUntil(position);
            PairCount = 0;
            if (_search == SearchKind.Prefixes) return SearchPrefixes(position, maximum);
            if (position + PrefixBytes > _end) return default;
            if (_search == SearchKind.Tree) return InsertTree(position, maximum);
            int candidate = InsertChain(position);
            int longest = PrefixBytes - 1;
            int pairs = 0;
            int limit = Math.Max(1, position - _window);
            for (int depth = 0; candidate >= limit && depth < _depth && longest < maximum; depth++) {
                if (_bytes[candidate + longest] == _bytes[position + longest]) {
                    int length = Compare(_bytes, candidate, position, maximum);
                    if (length > longest) {
                        longest = length;
                        _pairLengths[pairs] = length;
                        _pairDistances[pairs++] = position - candidate - 1;
                    }
                }
                if (candidate == limit) break;
                candidate = _links[candidate & _linkMask];
            }
            PairCount = pairs;
            return pairs == 0 ? default : new Match(longest, _pairDistances[pairs - 1]);
        }

        /// <summary>How long the match at a repeated distance is. Lengths below two are reported only for the
        /// latest distance, the one a single-byte repeat can use.</summary>
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        internal int RepeatLength(int position, int distance, int maximum, bool latest) {
            if (distance >= _window || distance >= position - 1) return 0;
            int prior = position - distance - 1;
            if (_bytes[prior] != _bytes[position]) return 0;
            if (maximum < 2 || _bytes[prior + 1] != _bytes[position + 1]) return latest ? 1 : 0;
            return Compare(_bytes, prior, position, maximum);
        }

        private int InsertChain(int position) {
            int hash = Hash(position);
            int previous = _heads[hash];
            _heads[hash] = position;
            _links[position & _linkMask] = previous;
            _nextIndex = position + 1;
            return previous;
        }

        private Match InsertTree(int position, int maximum) {
            byte[] bytes = _bytes;
            int slots = _slots;
            int hash = Hash(position);
            int candidate = _heads[hash];
            _heads[hash] = position;
            _nextIndex = position + 1;
            int mask = _linkMask;
            int visits = _depth;
            int limit = Math.Max(1, position - _window);
            int[] links = _links;
            int own = 2 * (position & mask);
            ref int upper = ref links[own + 1];
            ref int lower = ref links[own];
            int bestLength = 0;
            int distance = 0;
            int pairs = 0;
            int compareLimit = Math.Min(_nice, _end - position);
            int shortHash = ShortHash((uint)(bytes[position] | bytes[position + 1] << 8 | bytes[position + 2] << 16));
            int recent = _shortHeads[shortHash];
            _shortHeads[shortHash] = position;
            if (maximum >= 3 && recent >= limit && position - recent <= ShortDistance) {
                int length = Compare(bytes, recent, position, Math.Min(maximum, compareLimit));
                if (length >= 3) {
                    bestLength = length;
                    _pairLengths[0] = length;
                    _pairDistances[0] = position - recent;
                    pairs = 1;
                }
            }
            // Every node below the last smaller node shares its common prefix with this position, and likewise
            // for the last larger node, so a comparison can start at the shorter of the two. Nodes inserted near the
            // end of the data were ordered on a shorter comparison, so the tree can break that rule there; the
            // chosen match is measured again from its first byte before it is returned.
            int lowerCommon = 0, upperCommon = 0;
            for (int depth = 0; candidate >= limit && depth < visits; depth++) {
                int known = Math.Min(lowerCommon, upperCommon);
                int common = known + Compare(bytes, candidate + known, position + known, compareLimit - known);
                int length = Math.Min(maximum, common);
                if (length > bestLength) {
                    bestLength = length;
                    distance = position - candidate;
                    _pairLengths[pairs] = length;
                    _pairDistances[pairs++] = distance;
                }
                // The node exactly one ring-span away shares the slot being overwritten.
                if (position - candidate >= slots) break;
                int slot = 2 * (candidate & mask);
                if (common == compareLimit) {
                    lower = links[slot];
                    upper = links[slot + 1];
                    return Measured(position, pairs, maximum);
                }
                if (bytes[candidate + common] < bytes[position + common]) {
                    lower = candidate;
                    lower = ref links[slot + 1];
                    candidate = lower;
                    lowerCommon = common;
                } else {
                    upper = candidate;
                    upper = ref links[slot];
                    candidate = upper;
                    upperCommon = common;
                }
            }
            lower = 0;
            upper = 0;
            return Measured(position, pairs, maximum);
        }

        /// <summary>Measures each found match again from its first byte and keeps those that still grow in length.</summary>
        private Match Measured(int position, int pairs, int maximum) {
            int limit = Math.Min(maximum, Math.Min(MaximumMatch, _end - position));
            int kept = 0;
            int longest = 0;
            for (int i = 0; i < pairs; i++) {
                int distance = _pairDistances[i];
                int length = Compare(_bytes, position - distance, position, limit);
                if (length <= longest) continue;
                longest = length;
                _pairLengths[kept] = length;
                _pairDistances[kept++] = distance - 1;
            }
            PairCount = kept;
            return kept == 0 ? default : new Match(longest, _pairDistances[kept - 1]);
        }

        private int Hash(int at) {
            uint prefix = (uint)(_bytes[at] | _bytes[at + 1] << 8 | _bytes[at + 2] << 16 | _bytes[at + 3] << 24);
            return (int)(unchecked(prefix * 0x9E3779B1u) >> _hashShift);
        }

        /// <summary>How many bytes match at <paramref name="prior"/> and <paramref name="at"/>, up to <paramref name="maximum"/>.</summary>
        private static int Compare(byte[] bytes, int prior, int at, int maximum) {
            int length = 0;
            // The buffer always holds a whole word past any compared byte or the comparison stops short of one.
            while (length <= maximum - sizeof(ulong)) {
                ulong difference = Load64(bytes, prior + length) ^ Load64(bytes, at + length);
                if (difference != 0) {
#if NET8_0_OR_GREATER
                    return length + (System.Numerics.BitOperations.TrailingZeroCount(difference) >> 3);
#else
                    while ((difference & 0xFF) == 0) { difference >>= 8; length++; }
                    return length;
#endif
                }
                length += sizeof(ulong);
            }
            while (length < maximum && bytes[prior + length] == bytes[at + length]) length++;
            return length;
        }

#if NET8_0_OR_GREATER
        private static ulong Load64(byte[] bytes, int offset) {
            ulong value = System.Runtime.CompilerServices.Unsafe.ReadUnaligned<ulong>(
                ref System.Runtime.CompilerServices.Unsafe.Add(ref System.Runtime.InteropServices.MemoryMarshal.GetArrayDataReference(bytes), offset));
            return BitConverter.IsLittleEndian ? value : BinaryPrimitives.ReverseEndianness(value);
        }
#else
        private static ulong Load64(byte[] bytes, int offset) => BinaryPrimitives.ReadUInt64LittleEndian(bytes.AsSpan(offset, sizeof(ulong)));
#endif
    }
}
