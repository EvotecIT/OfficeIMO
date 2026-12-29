using System.Collections;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Glyphs, widths and pair kerning of printable ASCII in one TrueType font, so text that never repeats is measured and
/// shaped by table lookups. Shared by every document that uses the font.
/// </summary>
/// <remarks>
/// It accepts only text that default Latin shaping leaves on its nominal glyphs, with kerning that each pair decides alone;
/// the shaped run is then the one the general shaper returns. Such text also has nothing to report: the font covers every
/// character, no ligature applies to it, and it has no marks or directional letters.
/// The nominal tables serve the shaping modes without OpenType features: they never kern, and leave text with a standard
/// ligature sequence to the general encoder.
/// </remarks>
internal sealed class PdfPlainText {
    internal const int CharacterCount = '~' - FirstCharacter + 1;
    private const int FirstCharacter = ' ';
    private const int MaximumLength = 1024;
    // A pair is read when first met. The adjustment is stored above the flags.
    private const int PairRead = 1, PairIndependent = 2, PairKept = 4, PairAdjustmentShift = 3;
    private const int MaximumAdjustment = 1 << 27;
    private static readonly string[] CharacterText = CreateCharacterText();

    private readonly OfficePlainLatinShaping? _shaping;
    private readonly int _unitsPerEm;
    private readonly int[] _glyphs = new int[CharacterCount];
    private readonly int[] _widths = new int[CharacterCount];
    private readonly bool[] _keptAtEnd = new bool[CharacterCount];
    private readonly int[] _pairs = new int[CharacterCount * CharacterCount];

    private PdfPlainText(PdfTrueTypeFontProgram font, OfficePlainLatinShaping? shaping) {
        _shaping = shaping;
        _unitsPerEm = font.UnitsPerEm;
        for (int index = 0; index < CharacterCount; index++) {
            char character = (char)(FirstCharacter + index);
            if (!font.TryGetGlyphId(character, out int glyph) || glyph <= 0 || glyph >= font.GlyphCount) continue;
            bool kept = true;
            if (shaping != null && (!shaping.TryGetGlyph(character, out int shaped, out kept) || shaped != glyph)) continue;
            _glyphs[index] = glyph;
            _widths[index] = font.GetGlyphWidth1000(glyph);
            _keptAtEnd[index] = kept;
        }
    }

    internal static PdfPlainText? TryCreate(PdfTrueTypeFontProgram font) {
        if (font.HasTracking || font.HasBitmapColorGlyphs) return null;
        OfficePlainLatinShaping? shaping = OfficeManagedTextShapingProvider.TryCreatePlainLatinShaping(font.FontName, font.FontDataForInspection, font.UnitsPerEm);
        return shaping == null ? null : new PdfPlainText(font, shaping);
    }

    /// <summary>Creates the tables for text written one glyph per character, or null when such text can have something to report.</summary>
    internal static PdfPlainText? TryCreateNominal(PdfTrueTypeFontProgram font) =>
        font.HasTracking || font.HasBitmapColorGlyphs || PdfTextDiagnostics.DeclinesLatinDefaults(font) ? null : new PdfPlainText(font, null);

    /// <summary>Whether these options shape text with the font's default Latin features and record what it uses.</summary>
    internal static bool Accepts(in PdfTextShapingOptions options) =>
        options.ShapingMode == PdfTextShapingMode.OpenTypeLigatures && options.ShapingProvider == null && options.FeatureSettings.IsDefault &&
        options.Direction is OfficeTextDirection.Auto or OfficeTextDirection.LeftToRight && options.ParagraphBidiLevels == null &&
        options.RecordGlyphUsage && options.ThrowOnMissingGlyph && !options.SkipLayoutControls && !options.ReportControlCharacters &&
        !options.PreservesPaintedGlyphs && !options.RetainPresentationForms;

    /// <summary>Measures text in 1/1000 em, or returns false when it needs the general shaper.</summary>
    internal bool TryMeasure(string text, out int advance) => TryMeasure(text, out advance, out _, out _);

    private bool TryMeasure(string text, out int advance, out bool letters, out bool kerned) {
        advance = 0;
        letters = kerned = false;
        if (text.Length is 0 or > MaximumLength) return false;
        int flags = PairIndependent | PairKept, left = -1;
        long total = 0;
        foreach (char character in text) {
            int right = character - FirstCharacter;
            if ((uint)right >= CharacterCount || _glyphs[right] == 0) return false;
            letters |= (uint)((character | 0x20) - 'a') <= 'z' - 'a';
            total += _widths[right];
            if (left >= 0) {
                int pair = GetPair(left, right);
                flags &= pair;
                int adjustment = pair >> PairAdjustmentShift;
                if (adjustment != 0) {
                    kerned = true;
                    total += PdfExternalTextShaper.ScaleToPdfUnits(adjustment, _unitsPerEm);
                }
            }
            left = right;
        }
        // The general shaper reports a width that is out of range.
        if (total is < int.MinValue or > int.MaxValue) return false;
        advance = (int)total;
        return (flags & PairIndependent) != 0 && (!letters || (flags & PairKept) != 0 && _keptAtEnd[left]);
    }

    /// <summary>Shapes text into the run the general shaper returns for it, or returns false when it needs that shaper.</summary>
    internal bool TryShape(string text, OfficeTextDirection direction, out PdfGlyphRun run) {
        if (!TryMeasure(text, out int _, out bool letters, out bool kerned)) {
            run = null!;
            return false;
        }
        int[]? adjustments = null;
        if (kerned) {
            adjustments = new int[text.Length];
            for (int index = 0; index + 1 < text.Length; index++)
                adjustments[index] = GetPair(text[index] - FirstCharacter, text[index + 1] - FirstCharacter) >> PairAdjustmentShift;
        }
        // Text without letters has no direction of its own.
        if (direction == OfficeTextDirection.Auto && letters) direction = OfficeTextDirection.LeftToRight;
        run = new PdfGlyphRun(new Glyphs(this, text, adjustments), Array.Empty<PdfTextEncodingDiagnostic>(), actualText: null, direction,
            preserveGlyphUnicode: true, isAutomaticallyShaped: true) { DesignAdvanceAdjustments = adjustments };
        return true;
    }

    /// <summary>The nominal glyph of each character, starting with the space; zero for one the font does not cover.</summary>
    internal int[] NominalGlyphs => _glyphs;

    /// <summary>The nominal glyph of a character of accepted text.</summary>
    internal int GetGlyph(char character) => _glyphs[character - FirstCharacter];

    /// <summary>The advance of a character of accepted text in 1/1000 em, with its kerning to the next one.</summary>
    internal int GetAdvance(string text, int index) {
        int current = text[index] - FirstCharacter, width = _widths[current];
        if (index + 1 >= text.Length) return width;
        int adjustment = GetPair(current, text[index + 1] - FirstCharacter) >> PairAdjustmentShift;
        return adjustment == 0 ? width : width + PdfExternalTextShaper.ScaleToPdfUnits(adjustment, _unitsPerEm);
    }

    /// <summary>The width of a character's glyph in 1/1000 em.</summary>
    internal int GetWidth(char character) => _widths[character - FirstCharacter];

    internal static string GetCharacterText(char character) => CharacterText[character - FirstCharacter];

    private int GetPair(int left, int right) {
        ref int known = ref _pairs[left * CharacterCount + right];
        int pair = Volatile.Read(ref known);
        return pair != 0 ? pair : ReadPair(left, right, ref known);
    }

    private int ReadPair(int left, int right, ref int known) {
        char first = (char)(FirstCharacter + left), second = (char)(FirstCharacter + right);
        int pair = PairRead;
        if (_shaping == null) {
            if (!(first == 'f' && second is 'f' or 'i' or 'l')) pair |= PairIndependent | PairKept;
        } else if (_shaping.TryGetPair(first, _glyphs[left], second, _glyphs[right], out int adjustment, out bool kept) &&
            adjustment is > -MaximumAdjustment and < MaximumAdjustment) {
            pair |= PairIndependent | adjustment << PairAdjustmentShift;
            // These sequences are reported when the font offers ligatures, whether or not a lookup covers them.
            if (kept && !(first == 'f' && second is 'f' or 'i' or 'l')) pair |= PairKept;
        }
        Volatile.Write(ref known, pair);
        return pair;
    }

    private static string[] CreateCharacterText() {
        var text = new string[CharacterCount];
        for (int index = 0; index < text.Length; index++) text[index] = ((char)(FirstCharacter + index)).ToString();
        return text;
    }

    /// <summary>The glyphs of accepted text, read from the font's tables instead of being stored with every run.</summary>
    private sealed class Glyphs : IReadOnlyList<PdfGlyphInfo> {
        private readonly PdfPlainText _font;
        private readonly string _text;
        private readonly int[]? _adjustments;

        internal Glyphs(PdfPlainText font, string text, int[]? adjustments) {
            _font = font;
            _text = text;
            _adjustments = adjustments;
        }

        public int Count => _text.Length;

        public PdfGlyphInfo this[int index] {
            get {
                int character = _text[index] - FirstCharacter;
                int width = _font._widths[character];
                int adjustment = _adjustments == null ? 0 : _adjustments[index];
                return PdfGlyphInfo.ForPlainCharacter(_font._glyphs[character], CharacterText[character], index, width,
                    adjustment == 0 ? width : width + PdfExternalTextShaper.ScaleToPdfUnits(adjustment, _font._unitsPerEm));
            }
        }

        public IEnumerator<PdfGlyphInfo> GetEnumerator() {
            for (int index = 0; index < _text.Length; index++) yield return this[index];
        }

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
