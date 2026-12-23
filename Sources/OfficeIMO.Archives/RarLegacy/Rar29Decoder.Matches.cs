namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class Rar29Decoder {
    private readonly record struct Match(int Distance, int Length);

    private sealed class MatchState {
        private const int PreviousMatch = 258;
        private const int FirstRecent = 259;
        private const int FirstShort = 263;
        private const int FirstNormal = 271;
        private static readonly Operand[] LengthSlots = BuildSlots(28, 2, static slot => slot < 8 ? 0 : 1 + (slot - 8) / 4);
        private static readonly Operand[] DistanceSlots = BuildSlots(DistanceCount, 1,
            static slot => slot < 4 ? 0 : slot < 36 ? 1 + (slot - 4) / 2 : slot < 48 ? 16 : 18);
        private static readonly Operand[] ShortSlots = {
            new(1, 2), new(5, 2), new(9, 3), new(17, 4), new(33, 5), new(65, 6), new(129, 6), new(193, 6)
        };

        private readonly int[] _recent = new int[4];
        private Match _previous;
        private int _lowNibble;
        private int _lowReuse;

        /// <summary>The filter programs, which carry over like the matches. Null until a command needs them.</summary>
        internal FilterPrograms? Programs { get; set; }

        internal void ResetLowDistance() {
            _lowNibble = 0;
            _lowReuse = 0;
        }

        internal Match Read(int symbol, Tables tables, PackedBits bits) {
            if (symbol == PreviousMatch) {
                if (_previous.Distance == 0) throw Invalid("A legacy RAR repeat command has no previous match.");
                return _previous;
            }

            int distance, length;
            int recentIndex = _recent.Length - 1;
            if (symbol < FirstShort) {
                recentIndex = symbol - FirstRecent;
                distance = _recent[recentIndex];
                if (distance == 0) throw Invalid("A legacy RAR match selects an unavailable recent distance.");
                int slot = ReadSecondary(tables.RecentLength, bits, "recent length");
                length = LengthSlots[slot].Read(bits);
            } else if (symbol < FirstNormal) {
                distance = ShortSlots[symbol - FirstShort].Read(bits);
                length = 2;
            } else {
                // New-distance commands share the recent length slots but start at length three.
                length = LengthSlots[symbol - FirstNormal].Read(bits) + 1;
                distance = ReadDistance(tables, bits);
                if (distance >= 8192) length++;
                if (distance >= 262144) length++;
            }
            for (int i = recentIndex; i > 0; i--) _recent[i] = _recent[i - 1];
            _recent[0] = distance;
            _previous = new Match(distance, length);
            return _previous;
        }

        private int ReadDistance(Tables tables, PackedBits bits) {
            int slot = ReadSecondary(tables.Distance, bits, "distance");
            Operand operand = DistanceSlots[slot];
            if (operand.Width < 4) return operand.Read(bits);

            int distance = operand.Base + (bits.Read(operand.Width - 4) << 4);
            if (_lowReuse != 0) {
                _lowReuse--;
            } else {
                int low = ReadSecondary(tables.LowDistance, bits, "low distance");
                if (low == 16) _lowReuse = 15;
                else _lowNibble = low;
            }
            return distance + _lowNibble;
        }

        private static int ReadSecondary(HuffmanTable? table, PackedBits bits, string name) =>
            table?.Read(bits) ?? throw Invalid($"A legacy RAR match needs the absent {name} alphabet.");

        private static Operand[] BuildSlots(int count, int firstBase, Func<int, int> widthFor) {
            var slots = new Operand[count];
            int @base = firstBase;
            for (int i = 0; i < slots.Length; i++) {
                int width = widthFor(i);
                slots[i] = new Operand(@base, width);
                @base += 1 << width;
            }
            return slots;
        }

        private readonly record struct Operand(int Base, int Width) {
            internal int Read(PackedBits bits) => Base + bits.Read(Width);
        }
    }
}
