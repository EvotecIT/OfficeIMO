using System.Runtime.CompilerServices;

namespace OfficeIMO.Archives.SevenZip;

internal sealed partial class LzmaArchiveEncoder {
    /// <summary>The search of the default level. Most of what a deep search finds is a recent position that shares a longer
    /// prefix, so this looks up the latest position for three and for six bytes and a group of the latest ones for eleven.</summary>
    private sealed partial class MatchFinder {
        // The words read to hash a position.
        private const int IndexedPrefixBytes = 2 * sizeof(ulong);
        private const int MaximumMediumHashBits = 18;
        private const int MaximumGroupBits = 17;
        // An entry is a position and, above it, more bits of the prefix's hash. They tell most positions that only share
        // the slot apart without a look at their bytes, which are rarely in the processor's cache.
        private const int PositionBits = 25;
        private const uint PositionMask = (1u << PositionBits) - 1;
        private readonly int _mediumShift;
        private readonly int _groupShift;
        // The latest position for each six-byte prefix.
        private readonly uint[] _mediumHeads = Array.Empty<uint>();
        // The latest positions for each eleven-byte prefix, newest first.
        private readonly uint[] _groups = Array.Empty<uint>();

        private Match SearchPrefixes(int position, int maximum) {
            byte[] bytes = _bytes;
            int limit = Math.Max(1, position - _window);
            int longest = 2;
            int pairs = 0;
            int candidate;
            if (position + IndexedPrefixBytes > _end) {
                // The end of the data isn't indexed until more follows, but a short match can still be found there.
                if (position + 3 > _end) return default;
                candidate = _shortHeads![ShortHash(bytes[position] | (uint)bytes[position + 1] << 8 | (uint)bytes[position + 2] << 16)];
                if (candidate >= limit && position - candidate <= ShortDistance) Take(bytes, candidate, position, maximum, ref longest, ref pairs);
                return Found(longest, pairs);
            }

            HashPrefixes(position, out int recent, out ulong medium, out ulong distant);
            ref int recentHead = ref _shortHeads![recent];
            candidate = recentHead;
            recentHead = position;
            if (candidate >= limit && position - candidate <= ShortDistance) Take(bytes, candidate, position, maximum, ref longest, ref pairs);

            ref uint mediumHead = ref _mediumHeads[(int)(medium >> _mediumShift)];
            uint tag = (uint)medium & ~PositionMask;
            uint entry = mediumHead;
            mediumHead = tag | (uint)position;
            candidate = (int)(entry & PositionMask);
            if ((entry & ~PositionMask) == tag && candidate >= limit) Take(bytes, candidate, position, maximum, ref longest, ref pairs);

            tag = (uint)distant & ~PositionMask;
            uint moved = tag | (uint)position;
            Span<uint> group = Group(distant);
            for (int i = 0; i < group.Length; i++) {
                entry = group[i];
                group[i] = moved;
                moved = entry;
                candidate = (int)(entry & PositionMask);
                if ((entry & ~PositionMask) == tag && candidate >= limit) Take(bytes, candidate, position, maximum, ref longest, ref pairs);
            }
            _nextIndex = position + 1;
            return Found(longest, pairs);
        }

        /// <summary>Reports a match that is already known, one byte into the position it was found at, without a search.</summary>
        internal Match Continue(int position, int length, int distance) {
            IndexUntil(position + 1);
            _pairLengths[0] = length;
            _pairDistances[0] = distance;
            return Found(length, 1);
        }

        private Match Found(int longest, int pairs) {
            PairCount = pairs;
            return pairs == 0 ? default : new Match(longest, _pairDistances[pairs - 1]);
        }

        /// <summary>Records the match at <paramref name="candidate"/> when it is longer than every one before it.</summary>
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private void Take(byte[] bytes, int candidate, int position, int maximum, ref int longest, ref int pairs) {
            if (longest >= maximum || bytes[candidate + longest] != bytes[position + longest]) return;
            int length = Compare(bytes, candidate, position, maximum);
            if (length <= longest) return;
            longest = length;
            _pairLengths[pairs] = length;
            _pairDistances[pairs++] = position - candidate - 1;
        }

        private void InsertPrefixes(int position) {
            HashPrefixes(position, out int recent, out ulong medium, out ulong distant);
            _shortHeads![recent] = position;
            _mediumHeads[(int)(medium >> _mediumShift)] = (uint)medium & ~PositionMask | (uint)position;
            Span<uint> group = Group(distant);
            for (int i = group.Length - 1; i > 0; i--) group[i] = group[i - 1];
            group[0] = (uint)distant & ~PositionMask | (uint)position;
            _nextIndex = position + 1;
        }

        private Span<uint> Group(ulong hash) => _groups.AsSpan((int)(hash >> _groupShift) * _depth, _depth);

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private void HashPrefixes(int position, out int recent, out ulong medium, out ulong distant) {
            const ulong Spread = 0x9E3779B97F4A7C15UL;
            const ulong Mix = 0xD6E8FEB86659FD93UL;
            ulong first = Load64(_bytes, position);
            ulong next = Load64(_bytes, position + sizeof(ulong));
            recent = ShortHash((uint)first & 0xFFFFFF);
            medium = unchecked((first << 16) * Spread);
            distant = unchecked((first * Spread ^ next << 40) * Mix);
        }

        private int ShortHash(uint prefix) => (int)(unchecked(prefix * 0x9E3779B1u) >> _shortHashShift);

        private void RebaseEntries(uint[] entries) {
            for (int i = 0; i < entries.Length; i++)
                entries[i] = (entries[i] & PositionMask) <= (uint)_window ? 0 : entries[i] - (uint)_window;
        }
    }
}
