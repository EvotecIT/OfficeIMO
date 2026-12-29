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

/// <summary>Encodes blocks as meta-blocks that each have their own literal, command and distance codes. Matches reach back
/// over earlier blocks, as far as the window.</summary>
internal sealed partial class ManagedBrotliEncoder {
    internal const int BlockSize = 128 * 1024;
    private const int CommandAlphabet = 704, DistanceAlphabet = 64, NoDistance = -1;
    private static readonly byte[] SmallInsertCodes = SmallCodes(InsertBase), SmallCopyCodes = SmallCodes(CopyBase);
    // The command symbols of each range of eight insert codes and eight copy codes, for commands with a distance of their own.
    private static readonly short[] Groups = { 2, 3, 6, 4, 5, 8, 7, 9, 10 };

    private readonly ManagedBrotliEncodeCode _literalCode = new(256), _commandCode = new(CommandAlphabet), _distanceCode = new(DistanceAlphabet);
    private readonly int[] _literalLanes = new int[3 * 256];
    // The last four distances, latest first, as the decoder has them at the start of a block.
    private readonly int[] _recent = { 4, 11, 15, 16 };
    private Command[] _commands = Array.Empty<Command>();
    private byte[] _literals = Array.Empty<byte>();

    internal ManagedBrotliEncoder(ManagedBrotliLevel level) {
        (WindowBits, _search, _longBits, _shortBits, _skipShift, _depth, _nice) = level switch {
            ManagedBrotliLevel.Store => (17, Search.None, 0, 0, 0, 0, 0),
            ManagedBrotliLevel.Fastest => (18, Search.Double, 15, 14, 4, 0, 0),
            ManagedBrotliLevel.Fast => (19, Search.Double, 16, 15, 5, 0, 0),
            ManagedBrotliLevel.Default => (20, Search.Bucket, 16, 16, 6, 0, 32),
            ManagedBrotliLevel.Best => (20, Search.Chain, 0, 17, 8, 16, 128),
            ManagedBrotliLevel.Smallest => (21, Search.Chain, 0, 17, 10, 64, int.MaxValue),
            _ => throw new ArgumentOutOfRangeException(nameof(level))
        };
        _window = (1 << WindowBits) - 16;
        AllocateTables();
    }

    internal int WindowBits { get; }

    /// <summary>Encodes the bytes that the caller placed in <see cref="Input"/>.</summary>
    internal void WriteBlock(ManagedBrotliBitWriter destination, int length) {
        int start = _end;
        _end += length;
        if (_search != Search.None && WriteCompressed(destination, start, length)) return;
        destination.Reserve(64);
        WriteBlockHeader(destination, length, raw: true);
        destination.Align();
        destination.WriteAligned(_source, start, length);
    }

    /// <summary>Writes the block unless it would take no less than its bytes do.</summary>
    private bool WriteCompressed(ManagedBrotliBitWriter destination, int start, int length) {
        if (_commands.Length == 0) {
            _commands = new Command[BlockSize / MinimumMatch + 2];
            _literals = new byte[BlockSize + 16];
        }
        int count = FindCommands(start, start + length, out int literals);
        Span<int> recent = stackalloc int[4];
        _recent.AsSpan().CopyTo(recent);
        long bits = CodeCommands(count, recent);
        CountLiterals(literals);
        // One block type in each category takes 13 bits, with no direct distances, no postfix and one tree everywhere.
        bits += _literalCode.Build() + _commandCode.Build() + _distanceCode.Build() + 13;
        int headerBits = 4 + LengthBits(length);
        int padding = (destination.Padding - headerBits) & 7;
        if (bits >= padding + 8L * length) return false;

        destination.Reserve(bits + headerBits);
        WriteBlockHeader(destination, length, raw: false);
        destination.Write(0, 13);
        _literalCode.WriteDescription(destination);
        _commandCode.WriteDescription(destination);
        _distanceCode.WriteDescription(destination);
        WriteCommands(destination, count);
        recent.CopyTo(_recent);
        return true;
    }

    private static int LengthBits(int length) => length <= 65536 ? 16 : 20;

    private static void WriteBlockHeader(ManagedBrotliBitWriter writer, int length, bool raw) {
        int lengthBits = LengthBits(length);
        writer.Write(0, 1); // Non-final block. The stream ends with ISLASTEMPTY.
        writer.Write((lengthBits - 16) >> 2, 2);
        writer.Write(length - 1, lengthBits);
        writer.Write(raw ? 1 : 0, 1);
    }

    /// <summary>Gives every command its symbols, counts them and returns how many extra bits they have.</summary>
    private long CodeCommands(int count, Span<int> recent) {
        int[] commandCounts = _commandCode.Counts, distanceCounts = _distanceCode.Counts;
        Array.Clear(commandCounts, 0, commandCounts.Length);
        Array.Clear(distanceCounts, 0, distanceCounts.Length);
        Command[] commands = _commands;
        int recent0 = recent[0], recent1 = recent[1], recent2 = recent[2], recent3 = recent[3];
        long extra = 0;
        for (int index = 0; index < count; index++) {
            ref Command command = ref commands[index];
            int insertCode = command.Literals < SmallInsertCodes.Length ? SmallInsertCodes[command.Literals] : LengthCode(InsertBase, command.Literals);
            int copyCode = command.Copy < SmallCopyCodes.Length ? SmallCopyCodes[command.Copy] : LengthCode(CopyBase, command.Copy);
            command.InsertCode = (byte)insertCode;
            command.CopyCode = (byte)copyCode;
            extra += InsertExtra[insertCode] + CopyExtra[copyCode];

            int distance = command.Distance, group = -1, symbol = NoDistance;
            if (distance == recent0) {
                // A command with short lengths can say this without a distance symbol.
                if (insertCode < 8 && copyCode < 16) group = copyCode >> 3;
                else symbol = 0;
            } else if (distance != 0) {
                if (distance == recent1) {
                    symbol = 1;
                } else if (distance == recent2) {
                    symbol = 2;
                } else if (distance == recent3) {
                    symbol = 3;
                } else if ((uint)(distance - recent0 + 3) <= 6) {
                    symbol = NearSymbol(distance - recent0) + 4;
                } else if ((uint)(distance - recent1 + 3) <= 6) {
                    symbol = NearSymbol(distance - recent1) + 10;
                } else {
                    int shifted = distance + 3, bits = Log2((uint)shifted) - 1, high = shifted >> bits;
                    symbol = 14 + 2 * bits + (high - 2);
                    command.Distance = shifted - (high << bits);
                    extra += bits;
                }
                recent3 = recent2;
                recent2 = recent1;
                recent1 = recent0;
                recent0 = distance;
            }
            if (group < 0) group = Groups[(insertCode >> 3) * 3 + (copyCode >> 3)];
            int code = group << 6 | (insertCode & 7) << 3 | (copyCode & 7);
            command.Symbol = (short)code;
            command.DistanceSymbol = (short)symbol;
            commandCounts[code]++;
            if (symbol >= 0) distanceCounts[symbol]++;
        }
        (recent[0], recent[1], recent[2], recent[3]) = (recent0, recent1, recent2, recent3);
        return extra;
    }

    /// <summary>The place of a difference from -3 to 3, but not 0, in the order -1, 1, -2, 2, -3, 3.</summary>
    private static int NearSymbol(int difference) => difference < 0 ? -2 * difference - 2 : 2 * difference - 1;

    /// <summary>Counts the literals, spreading consecutive bytes over four tables so repeats don't wait on each other.</summary>
    private void CountLiterals(int count) {
        int[] counts = _literalCode.Counts, lanes = _literalLanes;
        byte[] literals = _literals;
        Array.Clear(counts, 0, counts.Length);
        Array.Clear(lanes, 0, lanes.Length);
        int index = 0;
        for (; index <= count - 4; index += 4) {
            counts[literals[index]]++;
            lanes[literals[index + 1]]++;
            lanes[256 + literals[index + 2]]++;
            lanes[512 + literals[index + 3]]++;
        }
        for (; index < count; index++) counts[literals[index]]++;
        for (int value = 0; value < 256; value++) counts[value] += lanes[value] + lanes[256 + value] + lanes[512 + value];
    }

    private void WriteCommands(ManagedBrotliBitWriter destination, int count) {
        int[] literalCodes = _literalCode.Codes, commandCodes = _commandCode.Codes, distanceCodes = _distanceCode.Codes;
        byte[] literals = _literals;
        int literal = 0;
        ManagedBrotliBitWriter.Cursor bits = destination.Begin();
        foreach (ref readonly Command command in new ReadOnlySpan<Command>(_commands, 0, count)) {
            bits.AddCode(commandCodes[command.Symbol]);
            bits.Add((uint)(command.Literals - InsertBase[command.InsertCode]), InsertExtra[command.InsertCode]);
            bits.Store();
            bits.Add((uint)(command.Copy - CopyBase[command.CopyCode]), CopyExtra[command.CopyCode]);
            bits.Store();
            int end = literal + command.Literals;
            // Codes have at most 15 bits, so three fit above the seven that a store can leave.
            for (; literal <= end - 3; literal += 3) {
                bits.AddCode(literalCodes[literals[literal]]);
                bits.AddCode(literalCodes[literals[literal + 1]]);
                bits.AddCode(literalCodes[literals[literal + 2]]);
                bits.Store();
            }
            for (; literal < end; literal++) bits.AddCode(literalCodes[literals[literal]]);
            bits.Store();
            int symbol = command.DistanceSymbol;
            if (symbol >= 0) {
                bits.AddCode(distanceCodes[symbol]);
                if (symbol >= 16) bits.Add((uint)command.Distance, (symbol - 14) >> 1);
                bits.Store();
            }
        }
        destination.Resume(bits);
    }

    private static byte[] SmallCodes(int[] bases) {
        var codes = new byte[256];
        for (int length = bases[0]; length < codes.Length; length++) codes[length] = (byte)LengthCode(bases, length);
        return codes;
    }

    private static int LengthCode(int[] bases, int length) {
        int index = bases.Length - 1;
        while (bases[index] > length) index--;
        return index;
    }

    private static int Log2(uint value) {
#if NET8_0_OR_GREATER
        return System.Numerics.BitOperations.Log2(value);
#else
        int bit = 0;
        while ((value >>= 1) != 0) bit++;
        return bit;
#endif
    }

    /// <summary>A run of literals and the copy after it. The last one of a block can have no copy, which is a distance of 0.</summary>
    private struct Command {
        internal Command(int literals, int copy, int distance) {
            Literals = literals;
            Copy = copy;
            Distance = distance;
            Symbol = DistanceSymbol = 0;
            InsertCode = CopyCode = 0;
        }

        internal readonly int Literals;
        internal readonly int Copy;
        /// <summary>Its extra bits once the symbols are known.</summary>
        internal int Distance;
        internal short Symbol;
        internal short DistanceSymbol;
        internal byte InsertCode;
        internal byte CopyCode;
    }
}
