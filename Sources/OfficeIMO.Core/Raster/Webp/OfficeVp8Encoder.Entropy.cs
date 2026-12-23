namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    private const int CoefficientBands = 8;
    private const int CoefficientContexts = 3;
    private const int CoefficientNodes = 11;
    private const int ProbabilityCount = 4 * CoefficientBands * CoefficientContexts * CoefficientNodes;
    private const int LevelTokenCount = 11;
    private const int CostStride = LevelTokenCount + 2;
    // Positions in a row of token costs after the level tokens: ending the block here, and going on.
    private const int EndCost = LevelTokenCount, ContinueCost = LevelTokenCount + 1;
    private const int MaximumLevel = 2047;
    // 25 blocks of 16 coefficients, with at most 7 branches, 11 magnitude bits and a sign for each.
    private const int MaximumMacroblockTokens = 8 * 1024;
    private const int MaximumBufferedTokens = 4 * 1024 * 1024;
    // How many branches seen the default probabilities count for in a cost estimate.
    private const int DefaultProbabilityWeight = 16;

    private static readonly int[] CoefficientBand = { 0, 1, 2, 3, 6, 4, 5, 6, 6, 6, 6, 6, 6, 6, 6, 7, 7 };
    private static readonly int[] ZigZag = { 0, 1, 4, 8, 5, 2, 3, 6, 9, 12, 13, 10, 7, 11, 14, 15 };
    private static readonly int[] CategoryBase = { 5, 7, 11, 19, 35, 67 };

    // Bits are counted in units of 1/256.
    private static readonly int[] ZeroBitCosts = CreateZeroBitCosts();
    private static readonly byte[] LevelTokens = CreateLevelTokens();
    private static readonly int[] LevelExtraCosts = CreateLevelExtraCosts();

    // The probabilities that tokens name: the coefficients' own, then every fixed one.
    private readonly byte[] _probabilities = CreateProbabilities();
    // How often each branch was not taken, then taken.
    private readonly int[] _branchCounts = new int[ProbabilityCount * 2];
    private readonly int[] _tokenCosts = new int[4 * CoefficientBands * CoefficientContexts * CostStride];
    // Each token is a branch: twice the position of its probability, plus the direction taken. Positions past the
    // coefficient probabilities stand for the fixed probabilities 0 through 255.
    private readonly ushort[] _tokens;
    private int _tokenCount;
    private int _countedTokens;
    private int _nextRefresh;
    private bool _probabilitiesFixed;

    private static int BranchCost(int probability, int bit) => ZeroBitCosts[bit == 0 ? probability : 256 - probability];

    private static byte[] CreateProbabilities() {
        var probabilities = new byte[ProbabilityCount + 256];
        Buffer.BlockCopy(OfficeVp8Tables.DefaultCoeffProbs, 0, probabilities, 0, ProbabilityCount);
        for (int probability = 0; probability < 256; probability++) probabilities[ProbabilityCount + probability] = (byte)probability;
        return probabilities;
    }

    private static int[] CreateZeroBitCosts() {
        var costs = new int[257];
        for (int probability = 0; probability <= 256; probability++) {
            costs[probability] = (int)Math.Round(-256D * Math.Log(Math.Max(1, probability) / 256D, 2D));
        }
        return costs;
    }

    private static int GetCategory(int level) {
        int category = 0;
        while (category < CategoryBase.Length - 1 && level >= CategoryBase[category + 1]) category++;
        return category;
    }

    private static byte[] CreateLevelTokens() {
        var tokens = new byte[MaximumLevel + 1];
        for (int level = 0; level < tokens.Length; level++) tokens[level] = (byte)(level < 5 ? level : 5 + GetCategory(level));
        return tokens;
    }

    // The sign and the bits below the token's range.
    private static int[] CreateLevelExtraCosts() {
        var costs = new int[MaximumLevel + 1];
        for (int level = 1; level < costs.Length; level++) {
            costs[level] = 256;
            if (level < 5) continue;
            int category = GetCategory(level), extra = level - CategoryBase[category];
            byte[] probabilities = OfficeVp8Tables.CoefficientCategoryProbabilities[category];
            for (int bit = 0; bit < probabilities.Length; bit++) {
                costs[level] += BranchCost(probabilities[bit], (extra >> (probabilities.Length - bit - 1)) & 1);
            }
        }
        return costs;
    }

    /// <summary>Records one block of levels in zigzag order and returns whether any of them is not zero.</summary>
    private bool RecordBlock(int blockType, int context, int first, short[] levels, int offset) {
        int last = CoefficientsPerBlock - 1;
        while (last >= first && levels[offset + last] == 0) last--;
        ushort[] tokens = _tokens;
        int count = _tokenCount;
        bool previousWasZero = false;
        for (int index = first; index < CoefficientsPerBlock; index++) {
            int node = ((blockType * CoefficientBands + CoefficientBand[index]) * CoefficientContexts + context) * CoefficientNodes * 2;
            if (index > last) {
                // The last coefficient recorded was not zero, so the end can be signalled.
                tokens[count++] = (ushort)node;
                break;
            }
            // A zero is never followed by the end of the block, so its successor leaves that choice out.
            if (!previousWasZero) tokens[count++] = (ushort)(node + 1);
            int level = levels[offset + index], magnitude = Math.Abs(level);
            previousWasZero = magnitude == 0;
            if (previousWasZero) {
                tokens[count++] = (ushort)(node + 2);
                context = 0;
                continue;
            }
            tokens[count++] = (ushort)(node + 3);
            if (magnitude == 1) {
                tokens[count++] = (ushort)(node + 4);
                context = 1;
            } else {
                tokens[count++] = (ushort)(node + 5);
                count = RecordMagnitude(tokens, count, node, magnitude);
                context = 2;
            }
            tokens[count++] = FixedToken(128, level < 0 ? 1 : 0);
        }
        _tokenCount = count;
        return last >= first;
    }

    private static ushort FixedToken(int probability, int bit) => (ushort)(2 * (ProbabilityCount + probability) + bit);

    // Two to four have codes of their own; larger magnitudes name a range and the offset inside it.
    private static int RecordMagnitude(ushort[] tokens, int count, int node, int magnitude) {
        if (magnitude <= 4) {
            tokens[count++] = (ushort)(node + 6);
            tokens[count++] = (ushort)(node + 8 + (magnitude > 2 ? 1 : 0));
            if (magnitude > 2) tokens[count++] = (ushort)(node + 10 + (magnitude - 3));
            return count;
        }
        tokens[count++] = (ushort)(node + 7);
        int category = GetCategory(magnitude);
        if (category < 2) {
            tokens[count++] = (ushort)(node + 12);
            tokens[count++] = (ushort)(node + 14 + category);
        } else {
            tokens[count++] = (ushort)(node + 13);
            tokens[count++] = (ushort)(node + 16 + (category >= 4 ? 1 : 0));
            tokens[count++] = (ushort)(node + (category < 4 ? 18 : 20) + (category & 1));
        }
        byte[] extraProbabilities = OfficeVp8Tables.CoefficientCategoryProbabilities[category];
        int extra = magnitude - CategoryBase[category];
        for (int bit = 0; bit < extraProbabilities.Length; bit++) {
            tokens[count++] = FixedToken(extraProbabilities[bit], (extra >> (extraProbabilities.Length - bit - 1)) & 1);
        }
        return count;
    }

    /// <summary>Adds the tokens recorded since the last call to the branch counts.</summary>
    private void CountTokens() {
        int[] counts = _branchCounts;
        for (int index = _countedTokens; index < _tokenCount; index++) {
            int token = _tokens[index];
            if (token < counts.Length) counts[token]++;
        }
        _countedTokens = _tokenCount;
    }

    private static int FitProbability(long zeros, long ones) {
        long total = zeros + ones;
        return total == 0 ? 128 : (int)Math.Max(1, Math.Min(255, (zeros * 256 + total / 2) / total));
    }

    /// <summary>Estimates what each token costs from the tokens recorded so far.</summary>
    private void RefreshTokenCosts() {
        // Later tokens change the estimate less and less.
        if (_tokenCount - _countedTokens < _nextRefresh) return;
        CountTokens();
        _nextRefresh = Math.Max(1024, _tokenCount / 8);
        var branch = new int[CoefficientNodes * 2];
        for (int position = 0; position < ProbabilityCount / CoefficientNodes; position++) {
            for (int node = 0; node < CoefficientNodes; node++) {
                int index = position * CoefficientNodes + node, probability = _probabilities[index];
                if (!_probabilitiesFixed) {
                    // Few counts say little, so the default keeps some weight.
                    int prior = OfficeVp8Tables.DefaultCoeffProbs[index];
                    probability = FitProbability(_branchCounts[2 * index] + (long)prior * DefaultProbabilityWeight / 256,
                        _branchCounts[2 * index + 1] + (long)(256 - prior) * DefaultProbabilityWeight / 256);
                }
                branch[2 * node] = BranchCost(probability, 0);
                branch[2 * node + 1] = BranchCost(probability, 1);
            }
            int at = position * CostStride;
            int[] costs = _tokenCosts;
            costs[at + EndCost] = branch[0];
            costs[at + ContinueCost] = branch[1];
            costs[at] = branch[2];
            int nonZero = branch[3], large = nonZero + branch[5], range = large + branch[7], high = range + branch[13];
            costs[at + 1] = nonZero + branch[4];
            costs[at + 2] = large + branch[6] + branch[8];
            costs[at + 3] = large + branch[6] + branch[9] + branch[10];
            costs[at + 4] = large + branch[6] + branch[9] + branch[11];
            costs[at + 5] = range + branch[12] + branch[14];
            costs[at + 6] = range + branch[12] + branch[15];
            costs[at + 7] = high + branch[16] + branch[18];
            costs[at + 8] = high + branch[16] + branch[19];
            costs[at + 9] = high + branch[17] + branch[20];
            costs[at + 10] = high + branch[17] + branch[21];
        }
    }

    /// <summary>
    /// Writes the recorded tokens. The first call fits the probabilities to the tokens recorded until then; an image
    /// with more tokens than the buffer holds keeps those probabilities for the rest.
    /// </summary>
    private void FlushTokens() {
        CountTokens();
        if (!_probabilitiesFixed) {
            _probabilitiesFixed = true;
            for (int index = 0; index < ProbabilityCount; index++) {
                int zeros = _branchCounts[2 * index], ones = _branchCounts[2 * index + 1];
                int current = _probabilities[index], fitted = FitProbability(zeros, ones), update = OfficeVp8Tables.CoeffUpdateProbs[index];
                long saved = (long)zeros * (BranchCost(current, 0) - BranchCost(fitted, 0)) +
                    (long)ones * (BranchCost(current, 1) - BranchCost(fitted, 1));
                if (saved > 8 * 256 + BranchCost(update, 1) - BranchCost(update, 0)) _probabilities[index] = (byte)fitted;
            }
        }
        _tokenWriter.WriteTokens(_tokens, _tokenCount, _probabilities);
        _tokenCount = _countedTokens = 0;
    }
}
