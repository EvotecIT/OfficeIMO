using static OfficeIMO.Compression.ManagedBrotliData;

namespace OfficeIMO.Compression;

internal enum ManagedBrotliLevel {
    Store,
    Fastest,
    Fast,
    Default,
    Best,
    Smallest
}

/// <summary>Encodes independently matched meta-blocks with block-local literal, command and distance codes.</summary>
internal sealed class ManagedBrotliEncoder {
    private readonly int _windowLimit, _searchDepth;
    private readonly bool _lazy;
    private readonly int[]? _heads, _previous;

    internal ManagedBrotliEncoder(ManagedBrotliLevel level) {
        (WindowBits, _searchDepth) = level switch {
            ManagedBrotliLevel.Store => (16, 0),
            ManagedBrotliLevel.Fastest => (16, 1),
            ManagedBrotliLevel.Fast => (17, 4),
            ManagedBrotliLevel.Default => (18, 12),
            ManagedBrotliLevel.Best => (19, 32),
            ManagedBrotliLevel.Smallest => (20, 96),
            _ => throw new ArgumentOutOfRangeException(nameof(level))
        };
        BlockSize = 1 << WindowBits;
        _windowLimit = BlockSize - 16;
        _lazy = _searchDepth >= 12;
        if (_searchDepth != 0) {
            _heads = new int[1 << 16];
            _previous = new int[BlockSize];
        }
    }

    internal int WindowBits { get; }
    internal int BlockSize { get; }

    internal void WriteBlock(ManagedBrotliBitWriter destination, byte[] bytes, int length, CancellationToken token) {
        int lengthBits = length <= 65536 ? 16 : length <= 1048576 ? 20 : 24;
        if (_searchDepth != 0) {
            using var compressed = new MemoryStream();
            var candidate = new ManagedBrotliBitWriter(compressed);
            WriteBlockHeader(candidate, length, lengthBits, raw: false);
            Encode(candidate, bytes, length, token);
            int padding = (8 - ((int)destination.BitLength + 4 + lengthBits)) & 7;
            long rawBits = 4L + lengthBits + padding + (long)length * 8;
            if (candidate.BitLength < rawBits) {
                long lengthInBits = candidate.BitLength;
                candidate.Align();
                candidate.Drain();
                destination.Append(compressed.GetBuffer(), lengthInBits);
                return;
            }
        }

        WriteBlockHeader(destination, length, lengthBits, raw: true);
        destination.Align();
        destination.WriteAligned(bytes, length);
    }

    private static void WriteBlockHeader(ManagedBrotliBitWriter writer, int length, int lengthBits, bool raw) {
        writer.Write(0, 1); // Non-final block. The stream ends with ISLASTEMPTY.
        writer.Write((lengthBits - 16) >> 2, 2);
        writer.Write(length - 1, lengthBits);
        writer.Write(raw ? 1 : 0, 1);
    }

    private void Encode(ManagedBrotliBitWriter writer, byte[] bytes, int length, CancellationToken token) {
        var commands = FindMatches(bytes, length, token);
        var literalCounts = new int[256];
        var commandCounts = new int[704];
        var distanceCounts = new int[64];
        foreach (Command command in commands) {
            commandCounts[command.Symbol]++;
            if (command.Distance != 0) distanceCounts[command.DistanceSymbol]++;
            int end = command.Start + command.Literals;
            for (int i = command.Start; i < end; i++) literalCounts[bytes[i]]++;
        }

        var literals = new ManagedBrotliEncodeCode(literalCounts);
        var lengths = new ManagedBrotliEncodeCode(commandCounts);
        var distances = new ManagedBrotliEncodeCode(distanceCounts);
        // One block type in each category, direct/postfix counts zero, LSB6 mode, one tree per map.
        writer.Write(0, 13);
        literals.WriteHeader(writer);
        lengths.WriteHeader(writer);
        distances.WriteHeader(writer);
        foreach (Command command in commands) {
            lengths.Write(writer, command.Symbol);
            writer.Write(command.Literals - InsertBase[command.InsertCode], InsertExtra[command.InsertCode]);
            writer.Write(command.Copy - CopyBase[command.CopyCode], CopyExtra[command.CopyCode]);
            int end = command.Start + command.Literals;
            for (int i = command.Start; i < end; i++) literals.Write(writer, bytes[i]);
            if (command.Distance != 0) {
                distances.Write(writer, command.DistanceSymbol);
                writer.Write(command.DistanceExtra, command.DistanceBits);
            }
        }
    }

    private List<Command> FindMatches(byte[] bytes, int length, CancellationToken token) {
        for (int i = 0; i < _heads!.Length; i++) _heads[i] = -1;
        var commands = new List<Command>();
        int anchor = 0, position = 0, untilCancellation = 0;
        while (position <= length - 4) {
            if (position >= untilCancellation) {
                token.ThrowIfCancellationRequested();
                untilCancellation = position + 4096;
            }
            int previous = AddPosition(bytes, position);
            int match = FindMatch(bytes, length, position, previous, 3, out int distance);
            if (match < 4) { position++; continue; }

            if (_lazy && position < length - 4 && match < length - position - 1) {
                int next = _heads[Hash(bytes, position + 1)];
                int nextMatch = FindMatch(bytes, length, position + 1, next, match, out _);
                if (nextMatch > match) { position++; continue; }
            }

            commands.Add(new Command(anchor, position - anchor, match, distance));
            int end = position + match;
            for (int i = position + 1; i < end && i <= length - 4; i++) AddPosition(bytes, i);
            anchor = position = end;
        }
        if (anchor < length) commands.Add(new Command(anchor, length - anchor, 2, 0));
        return commands;
    }

    private int FindMatch(byte[] bytes, int length, int position, int candidate, int minimum, out int distance) {
        int best = minimum;
        int maximum = length - position;
        int limit = Math.Max(0, position - _windowLimit);
        distance = 0;
        for (int attempts = 0; candidate >= limit && attempts < _searchDepth; attempts++, candidate = _previous![candidate]) {
            if (bytes[candidate + best] != bytes[position + best] || bytes[candidate] != bytes[position]) continue;
            int count = 1;
            while (count < maximum && bytes[candidate + count] == bytes[position + count]) count++;
            if (count <= best) continue;
            best = count;
            distance = position - candidate;
            if (count == maximum) break;
        }
        return best;
    }

    private int AddPosition(byte[] bytes, int position) {
        int hash = Hash(bytes, position);
        int previous = _heads![hash];
        _heads[hash] = position;
        _previous![position] = previous;
        return previous;
    }

    private static int Hash(byte[] bytes, int position) {
        uint value = (uint)(bytes[position] | bytes[position + 1] << 8 | bytes[position + 2] << 16 | bytes[position + 3] << 24);
        return (int)(unchecked(value * 2654435761u) >> 16);
    }

    private readonly struct Command {
        internal Command(int start, int literals, int copy, int distance) {
            Start = start; Literals = literals; Copy = copy; Distance = distance;
            InsertCode = LengthCode(InsertBase, literals);
            CopyCode = LengthCode(CopyBase, copy);
            int group = 2;
            while (InsertGroup[group] != (InsertCode & ~7) || CopyGroup[group] != (CopyCode & ~7)) group++;
            Symbol = (group << 6) | ((InsertCode & 7) << 3) | (CopyCode & 7);

            DistanceSymbol = DistanceBits = DistanceExtra = 0;
            if (distance == 0) return;
            int shifted = distance + 3;
            int bits = 1;
            while (shifted >= 1 << (bits + 2)) bits++;
            int high = shifted >> bits;
            DistanceSymbol = 16 + 2 * (bits - 1) + (high - 2);
            DistanceBits = bits;
            DistanceExtra = shifted - (high << bits);
        }

        internal int Start { get; }
        internal int Literals { get; }
        internal int Copy { get; }
        internal int Distance { get; }
        internal int InsertCode { get; }
        internal int CopyCode { get; }
        internal int Symbol { get; }
        internal int DistanceSymbol { get; }
        internal int DistanceBits { get; }
        internal int DistanceExtra { get; }

        private static int LengthCode(int[] bases, int length) {
            int index = Array.BinarySearch(bases, length);
            return index < 0 ? ~index - 1 : index;
        }
    }
}
