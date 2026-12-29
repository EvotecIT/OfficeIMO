namespace OfficeIMO.Drawing;

public sealed partial class OfficeTrueTypeFont {
    private const int FirstPlainCharacter = 0x20;
    private const int PlainCharacterCount = 0x7F - FirstPlainCharacter;
    private PlainTextMetrics? _plainText;

    /// <summary>Measures text as <see cref="Measure"/> does when its width needs only remembered advances and pairs.</summary>
    internal bool TryMeasurePlainText(string text, double fontSize, out double width) {
        width = 0D;
        return _variations == null && _tracking == null && TryMeasureScaledPlainText(text, ScaleFor(fontSize), out width);
    }

    /// <summary>
    /// Measures printable ASCII text from remembered advances and pair adjustments, adding them in the order and with
    /// the arithmetic of a positioned run. Returns false for other characters, a character without a glyph, and a pair
    /// whose adjustment also moves the glyph after it, because the next pair then depends on the run.
    /// </summary>
    private bool TryMeasureScaledPlainText(string text, double scale, out double width) {
        width = 0D;
        PlainTextMetrics metrics = Volatile.Read(ref _plainText) ?? CreatePlainTextMetrics();
        int left = -1;
        foreach (char character in text) {
            int right = character - FirstPlainCharacter;
            if ((uint)right >= PlainCharacterCount || metrics.Glyphs[right] == 0) return false;
            if (left >= 0) {
                if (!TryGetPlainPairAdvance(metrics, left, right, out int adjustment)) return false;
                width += checked(metrics.Advances[left] + adjustment) * scale;
            }
            left = right;
        }
        if (left >= 0) width += metrics.Advances[left] * scale;
        return true;
    }

    private bool TryGetPlainPairAdvance(PlainTextMetrics metrics, int left, int right, out int adjustment) {
        ref int known = ref metrics.Pairs[left * PlainCharacterCount + right];
        int value = Volatile.Read(ref known);
        if (value == 0) {
            bool independent = _kerning.TryGetIndependentPairAdvance(metrics.Glyphs[left], metrics.Glyphs[right],
                left + FirstPlainCharacter, right + FirstPlainCharacter, out int advance) && Math.Abs((long)advance) < 1 << 28;
            // Zero marks an unread pair, so the adjustment is stored above a marker bit.
            value = independent ? advance * 4 + 1 : 2;
            Volatile.Write(ref known, value);
        }
        adjustment = value >> 2;
        return (value & 1) != 0;
    }

    private PlainTextMetrics CreatePlainTextMetrics() {
        var metrics = new PlainTextMetrics();
        for (int index = 0; index < PlainCharacterCount; index++) {
            int glyph = MapGlyph(index + FirstPlainCharacter);
            if (glyph is <= 0 or > ushort.MaxValue) continue;
            metrics.Glyphs[index] = (ushort)glyph;
            metrics.Advances[index] = AdvanceWidth((ushort)glyph);
        }
        return Interlocked.CompareExchange(ref _plainText, metrics, null) ?? metrics;
    }

    private sealed class PlainTextMetrics {
        internal readonly ushort[] Glyphs = new ushort[PlainCharacterCount];
        internal readonly int[] Advances = new int[PlainCharacterCount];
        internal readonly int[] Pairs = new int[PlainCharacterCount * PlainCharacterCount];
    }
}
