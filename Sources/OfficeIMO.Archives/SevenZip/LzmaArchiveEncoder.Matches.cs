using System.Buffers.Binary;

namespace OfficeIMO.Archives.SevenZip;

internal sealed partial class LzmaArchiveEncoder {
    private readonly record struct Match(int Length, int Distance);

    /// <summary>Finds matches within the declared dictionary using a bounded chain or a suffix tree per hash.</summary>
    private sealed class MatchFinder {
        private const int HashBits = 17;
        private const int PrefixBytes = 3;
        private readonly int _window;
        private readonly int _depth;
        private readonly bool _tree;
        private readonly int _capacity;
        private readonly int[] _heads = new int[1 << HashBits];
        private int[] _links;
        private int[]? _right;
        private byte[] _bytes;
        private int _end = 1;
        private int _nextIndex = 1;

        internal MatchFinder(int window, int depth, bool tree, int chunk) {
            _window = window;
            _depth = depth;
            _tree = tree;
            _capacity = 2 * window + chunk + 1;
            _bytes = new byte[chunk + 1];
            _links = new int[Math.Min(chunk, window)];
            if (tree) _right = new int[_links.Length];
        }

        internal byte[] Bytes => _bytes;

        internal int Append(byte[] input, int count) {
            if (_end + count > _capacity) {
                Buffer.BlockCopy(_bytes, _window, _bytes, 0, _end - _window);
                _end -= _window;
                _nextIndex -= _window;
                Rebase(_heads);
                Rebase(_links);
                if (_right != null) Rebase(_right);
            }
            if (_end + count > _bytes.Length)
                Array.Resize(ref _bytes, Math.Min(_capacity, Math.Max(_bytes.Length * 2, _end + count)));
            if (_end + count > _links.Length && _links.Length < _window) {
                int length = Math.Min(_window, _links.Length * 2);
                while (length < _end + count && length < _window) length *= 2;
                Array.Resize(ref _links, length);
                if (_tree) Array.Resize(ref _right, length);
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
        }

        private void Rebase(int[] positions) {
            for (int i = 0; i < positions.Length; i++) positions[i] = Math.Max(0, positions[i] - _window);
        }

        internal void IndexUntil(int end) {
            while (_nextIndex < end && _nextIndex + PrefixBytes <= _end) {
                if (_tree) InsertTree(_nextIndex, 0);
                else InsertChain(_nextIndex);
            }
        }

        internal void IndexUniform(int start, int end) {
            // Keep a representative every match length and the last complete prefix. The following
            // chunk indexes the two remaining positions when their full prefixes become available.
            for (int position = start; position < end - PrefixBytes; position += MaximumMatch) {
                if (_tree) InsertTree(position, 0);
                else InsertChain(position);
            }
            int last = end - PrefixBytes;
            if (_tree) InsertTree(last, 0);
            else InsertChain(last);
        }

        internal Match Search(int position, int maximum) {
            IndexUntil(position);
            if (position + PrefixBytes > _end) return default;
            if (_tree) return InsertTree(position, maximum);
            int candidate = InsertChain(position);
            int longest = PrefixBytes - 1;
            int distance = 0;
            int limit = Math.Max(1, position - _window);
            for (int depth = 0; candidate >= limit && depth < _depth && longest < maximum; depth++) {
                if (_bytes[candidate + longest] == _bytes[position + longest]) {
                    int length = Compare(candidate, position, maximum);
                    if (length > longest) {
                        longest = length;
                        distance = position - candidate;
                    }
                }
                if (candidate == limit) break;
                candidate = _links[candidate & (_links.Length - 1)];
            }
            return distance == 0 ? default : new Match(longest, distance - 1);
        }

        internal int RepeatLength(int position, int distance, int maximum) =>
            distance < _window && distance < position - 1 ? Compare(position - distance - 1, position, maximum) : 0;

        private int InsertChain(int position) {
            int hash = Hash(position);
            int previous = _heads[hash];
            _heads[hash] = position;
            _links[position & (_links.Length - 1)] = previous;
            _nextIndex = position + 1;
            return previous;
        }

        private Match InsertTree(int position, int maximum) {
            int hash = Hash(position);
            int candidate = _heads[hash];
            _heads[hash] = position;
            _nextIndex = position + 1;
            int mask = _links.Length - 1;
            int limit = Math.Max(1, position - _window);
            ref int lower = ref _links[position & mask];
            ref int upper = ref _right![position & mask];
            int bestLength = 0;
            int distance = 0;
            int compareLimit = Math.Min(MaximumMatch, _end - position);
            for (int depth = 0; candidate >= limit && depth < _depth; depth++) {
                int common = Compare(candidate, position, compareLimit);
                int length = Math.Min(maximum, common);
                if (length > bestLength) {
                    bestLength = length;
                    distance = position - candidate;
                }
                // The node exactly one ring-span away shares the slot being overwritten.
                if (position - candidate >= _links.Length) break;
                int slot = candidate & mask;
                if (common == compareLimit) {
                    lower = _links[slot];
                    upper = _right[slot];
                    return distance == 0 ? default : new Match(bestLength, distance - 1);
                }
                if (_bytes[candidate + common] < _bytes[position + common]) {
                    lower = candidate;
                    lower = ref _right[slot];
                    candidate = lower;
                } else {
                    upper = candidate;
                    upper = ref _links[slot];
                    candidate = upper;
                }
            }
            lower = 0;
            upper = 0;
            return distance == 0 ? default : new Match(bestLength, distance - 1);
        }

        private int Hash(int at) {
            uint prefix = (uint)(_bytes[at] | _bytes[at + 1] << 8 | _bytes[at + 2] << 16);
            return (int)(unchecked(prefix * 0x9E3779B1u) >> (32 - HashBits));
        }

        private int Compare(int prior, int at, int maximum) {
            int length = 0;
            while (length <= maximum - sizeof(ulong)
                && BinaryPrimitives.ReadUInt64LittleEndian(_bytes.AsSpan(prior + length, sizeof(ulong)))
                    == BinaryPrimitives.ReadUInt64LittleEndian(_bytes.AsSpan(at + length, sizeof(ulong)))) {
                length += sizeof(ulong);
            }
            while (length < maximum && _bytes[prior + length] == _bytes[at + length]) length++;
            return length;
        }
    }
}
