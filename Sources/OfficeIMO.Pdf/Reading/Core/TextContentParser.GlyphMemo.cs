namespace OfficeIMO.Pdf;

internal static partial class TextContentParser {
    private const int MaximumGlyphMemosPerFont = 4096;
    private const int MaximumPooledGlyphMemos = 16;
    private const int MaximumPooledGlyphMemoEntries = 1024;

    // Each content stream memoizes its fonts' codes; later streams on this thread reuse the cleared tables.
    [ThreadStatic]
    private static List<Dictionary<int, GlyphMemo>>? t_glyphMemoPool;

    private static Dictionary<int, GlyphMemo> RentGlyphMemo() {
        List<Dictionary<int, GlyphMemo>>? pool = t_glyphMemoPool;
        if (pool is null || pool.Count == 0) return new Dictionary<int, GlyphMemo>();
        Dictionary<int, GlyphMemo> memo = pool[pool.Count - 1];
        pool.RemoveAt(pool.Count - 1);
        return memo;
    }

    private static void ReturnGlyphMemos(Dictionary<string, Dictionary<int, GlyphMemo>>? memos) {
        if (memos is null) return;
        List<Dictionary<int, GlyphMemo>> pool = t_glyphMemoPool ??= new List<Dictionary<int, GlyphMemo>>();
        foreach (Dictionary<int, GlyphMemo> memo in memos.Values) {
            if (pool.Count >= MaximumPooledGlyphMemos || memo.Count > MaximumPooledGlyphMemoEntries) continue;
            memo.Clear();
            pool.Add(memo);
        }
    }

    private static int GetGlyphMemoKey(byte[] code) => code.Length == 1 ? code[0] : 0x10000 | (code[0] << 8) | code[1];

    // Decoded text and advance of one character code of one font resource; either may be unknown yet.
    private struct GlyphMemo {
        public string? Text;
        public double Width;
        public bool HasWidth;
        public SingleCidSpanEvidence? SingleCidEvidence;
    }

    // Spans adopt these immutable snapshots. The glyph memo retains just the last geometry
    // for a code and clears it when the content stream finishes.
    private sealed class SingleCidSpanEvidence {
        internal readonly double[] CharacterAdvances;
        internal readonly double[] GlyphPaintedAdvances;
        internal readonly byte[][] GlyphCodes;

        internal SingleCidSpanEvidence(byte[] glyphCode, double characterAdvance, double glyphPaintedAdvance) {
            CharacterAdvances = new[] { characterAdvance };
            GlyphPaintedAdvances = SameAdvance(characterAdvance, glyphPaintedAdvance)
                ? CharacterAdvances
                : new[] { glyphPaintedAdvance };
            GlyphCodes = new[] { glyphCode };
        }

        internal bool HasAdvances(double characterAdvance, double glyphPaintedAdvance) =>
            SameAdvance(CharacterAdvances[0], characterAdvance) &&
            SameAdvance(GlyphPaintedAdvances[0], glyphPaintedAdvance);

        private static bool SameAdvance(double left, double right) =>
            BitConverter.DoubleToInt64Bits(left) == BitConverter.DoubleToInt64Bits(right);
    }
}
