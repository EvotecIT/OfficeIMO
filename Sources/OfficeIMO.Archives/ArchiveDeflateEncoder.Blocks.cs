using OfficeIMO.Compression;

namespace OfficeIMO.Archives;

internal sealed partial class ArchiveDeflateEncoder {
    private enum BlockKind { Stored, Fixed, Dynamic }

    private const int LiteralAlphabet = 286, DistanceAlphabet = 30, CodeLengthAlphabet = 19;

    /// <summary>The code lengths and size of one block, with buffers that each plan refills.</summary>
    private sealed class BlockPlan {
        internal readonly byte[] LiteralLengths = new byte[LiteralAlphabet];
        internal readonly byte[] DistanceLengths = new byte[DistanceAlphabet];
        internal readonly byte[] CodeLengthLengths = new byte[CodeLengthAlphabet];
        internal readonly int[] Runs = new int[LiteralAlphabet + DistanceAlphabet];
        private readonly int[] _codeLengthFrequencies = new int[CodeLengthAlphabet];
        internal int LiteralCount, DistanceCount, CodeLengthCount, RunCount;
        internal long FixedBits, DynamicBits;

        internal void Fill(int[] literalFrequencies, int[] distanceFrequencies) {
            HuffmanLengths.Build(literalFrequencies, LiteralLengths, 15);
            HuffmanLengths.Build(distanceFrequencies, DistanceLengths, 15);
            int literalCount = LiteralAlphabet; while (literalCount > 257 && LiteralLengths[literalCount - 1] == 0) literalCount--;
            int distanceCount = DistanceAlphabet; while (distanceCount > 1 && DistanceLengths[distanceCount - 1] == 0) distanceCount--;
            RunCount = AppendCodeLengthRuns(LiteralLengths, literalCount, Runs, 0);
            RunCount = AppendCodeLengthRuns(DistanceLengths, distanceCount, Runs, RunCount);
            Array.Clear(_codeLengthFrequencies, 0, CodeLengthAlphabet);
            for (int index = 0; index < RunCount; index++) _codeLengthFrequencies[Runs[index] & 0xff]++;
            HuffmanLengths.Build(_codeLengthFrequencies, CodeLengthLengths, 7);
            int codeLengthCount = CodeLengthAlphabet;
            while (codeLengthCount > 4 && CodeLengthLengths[CodeLengthOrder[codeLengthCount - 1]] == 0) codeLengthCount--;

            long dynamicBits = 3 + 5 + 5 + 4 + 3L * codeLengthCount + DataBits(literalFrequencies, distanceFrequencies, LiteralLengths, DistanceLengths);
            for (int index = 0; index < RunCount; index++) {
                int symbol = Runs[index] & 0xff;
                dynamicBits += CodeLengthLengths[symbol] + (symbol == 16 ? 2 : symbol == 17 ? 3 : symbol == 18 ? 7 : 0);
            }
            FixedBits = 3 + DataBits(literalFrequencies, distanceFrequencies, FixedLiteralLengths, FixedDistanceLengths);
            DynamicBits = dynamicBits;
            LiteralCount = literalCount; DistanceCount = distanceCount; CodeLengthCount = codeLengthCount;
        }
    }

    private readonly record struct BlockChoice(int End, BlockKind Kind);

    private void FlushBlock(bool final) {
        int pending = _rawCount - _rawSaved;
        _literalFrequencies[256]++;
        BlockPlan whole = _plan;
        whole.Fill(_literalFrequencies, _distanceFrequencies);
        // A block that is cheapest stored as a whole is mostly incompressible, and its parts rarely do better.
        bool storeWhole = StoredBits(_rawCount, _bitCount & 7) <= Math.Min(whole.DynamicBits, whole.FixedBits);
        if (_effort.SplitIntervals > 1 && _symbols >= 512 && !storeWhole) {
            WritePartition(whole, final);
        } else {
            long storedBits = StoredBits(_rawCount, _bitCount & 7);
            BlockKind kind = storedBits <= whole.DynamicBits && storedBits <= whole.FixedBits ? BlockKind.Stored
                : whole.FixedBits <= whole.DynamicBits ? BlockKind.Fixed
                : BlockKind.Dynamic;
            WriteBlock(whole, kind, final, 0, _symbols, 0, _rawCount);
        }
        _blockStart += pending;
        _symbols = 0;
        _rawCount = 0;
        _rawSaved = 0;
        Array.Clear(_literalFrequencies, 0, _literalFrequencies.Length);
        Array.Clear(_distanceFrequencies, 0, _distanceFrequencies.Length);
        DrainOutput();
    }

    /// <summary>Finds the least expensive partition on an evenly spaced grid of token boundaries.
    /// The bit-position state accounts for the byte alignment required by stored blocks.</summary>
    private void WritePartition(BlockPlan whole, bool final) {
        int intervals = _effort.SplitIntervals;
        var tokens = new int[intervals + 1];
        var bytes = new int[intervals + 1];
        for (int i = 1; i <= intervals; i++) {
            tokens[i] = _symbols * i / intervals;
            bytes[i] = bytes[i - 1];
            for (int token = tokens[i - 1]; token < tokens[i]; token++)
                bytes[i] += _symbolDistances[token] == 0 ? 1 : _symbolLengths[token];
        }

        BlockPlan[,] plans = _partitionPlans ??= new BlockPlan[intervals, intervals + 1];
        var costs = new long[intervals + 1, 8];
        var choices = new BlockChoice[intervals, 8];
        for (int position = 0; position < 8; position++)
            costs[intervals, position] = final ? (8 - position) & 7 : 0;

        for (int start = intervals - 1; start >= 0; start--) {
            var literals = new int[286];
            var distances = new int[30];
            literals[256] = 1;
            for (int end = start + 1; end <= intervals; end++) {
                for (int token = tokens[end - 1]; token < tokens[end]; token++) {
                    int distance = _symbolDistances[token];
                    int value = _symbolLengths[token];
                    if (distance == 0) {
                        literals[value]++;
                    } else {
                        literals[257 + LengthCodes[value]]++;
                        distances[DistanceCodes[distance - 1]]++;
                    }
                }
                if (start == 0 && end == intervals) {
                    plans[start, end] = whole;
                } else {
                    (plans[start, end] ??= new BlockPlan()).Fill(literals, distances);
                }
            }
            for (int position = 0; position < 8; position++) {
                long minimum = long.MaxValue;
                BlockChoice choice = default;
                for (int end = intervals; end > start; end--) {
                    BlockPlan plan = plans[start, end];
                    Consider(BlockKind.Stored, StoredBits(bytes[end] - bytes[start], position), end);
                    Consider(BlockKind.Fixed, plan.FixedBits, end);
                    Consider(BlockKind.Dynamic, plan.DynamicBits, end);
                }
                choices[start, position] = choice;
                costs[start, position] = minimum;

                void Consider(BlockKind kind, long bits, int end) {
                    long total = bits + costs[end, (int)((position + bits) & 7)];
                    if (total >= minimum) return;
                    minimum = total;
                    choice = new BlockChoice(end, kind);
                }
            }
        }

        for (int start = 0; start < intervals;) {
            BlockChoice choice = choices[start, _bitCount & 7];
            int end = choice.End;
            WriteBlock(plans[start, end], choice.Kind, final && end == intervals,
                tokens[start], tokens[end], bytes[start], bytes[end] - bytes[start]);
            start = end;
        }
    }

    private void WriteBlock(BlockPlan plan, BlockKind kind, bool final, int start, int end, int rawStart, int rawCount) {
        if (kind == BlockKind.Stored) {
            WriteStored(final, rawStart, rawCount);
            return;
        }
        WriteBits(final ? 1 : 0, 1);
        if (kind == BlockKind.Fixed) {
            WriteBits(1, 2);
            WriteData(FixedLiteralCodes, FixedLiteralLengths, FixedDistanceCodes, FixedDistanceLengths, start, end);
            return;
        }
        WriteBits(2, 2);
        WriteBits(plan.LiteralCount - 257, 5);
        WriteBits(plan.DistanceCount - 1, 5);
        WriteBits(plan.CodeLengthCount - 4, 4);
        for (int index = 0; index < plan.CodeLengthCount; index++)
            WriteBits(plan.CodeLengthLengths[CodeLengthOrder[index]], 3);
        ushort[] codeLengthCodes = Codes(plan.CodeLengthLengths, _codeLengthCodes);
        for (int index = 0; index < plan.RunCount; index++) {
            int run = plan.Runs[index];
            int symbol = run & 0xff;
            WriteBits(codeLengthCodes[symbol], plan.CodeLengthLengths[symbol]);
            if (symbol == 16) WriteBits(run >> 8, 2);
            else if (symbol == 17) WriteBits(run >> 8, 3);
            else if (symbol == 18) WriteBits(run >> 8, 7);
        }
        WriteData(Codes(plan.LiteralLengths, _literalCodes), plan.LiteralLengths,
            Codes(plan.DistanceLengths, _distanceCodes), plan.DistanceLengths, start, end);
    }

    private static long DataBits(int[] literalFrequencies, int[] distanceFrequencies, byte[] literalLengths, byte[] distanceLengths) {
        long bits = 0;
        for (int symbol = 0; symbol < 286; symbol++) {
            int frequency = literalFrequencies[symbol];
            if (frequency == 0) continue;
            bits += (long)frequency * (literalLengths[symbol] + (symbol > 256 ? LengthExtraBits[symbol - 257] : 0));
        }
        for (int symbol = 0; symbol < 30; symbol++)
            bits += (long)distanceFrequencies[symbol] * (distanceLengths[symbol] + DistanceExtraBits[symbol]);
        return bits;
    }

}
