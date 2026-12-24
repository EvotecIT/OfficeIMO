using OfficeIMO.Core;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class TextContentParser {
    // Plain string extraction asks only for text and its position, so a run whose codes each map on their own is
    // read from one table per font. Every other run (unmapped or replaced codes, line breaks, invisible or stroked
    // text, marked content that changes the text) returns false here and takes the complete path, which also
    // reports every failure and limit.
    private sealed class PlainRunReader {
        private const int MaximumPooledFonts = 8;
        private const int MaximumPooledCharacters = 4096;
        private const int MaximumTwoByteGlyphsPerFont = 4096;

        [ThreadStatic] private static PlainRunReader? t_pooled;

        private readonly List<PlainFont> _fonts = new List<PlainFont>();
        private readonly byte[] _oneByteCode = new byte[1];
        private readonly byte[] _twoByteCode = new byte[2];
        private int _fontCount;
        private PlainFont? _current;
        private char[] _characters = new char[128];
        private int _length;

        private Func<string, PdfFontResource?> _resolveFont = null!;
        private Func<string, byte[], int, string> _decode = null!;
        private Func<string, byte[], double> _measure = null!;

        internal static PlainRunReader Rent(Func<string, PdfFontResource?> resolveFont,
            Func<string, byte[], int, string> decode, Func<string, byte[], double> measure) {
            PlainRunReader reader = t_pooled ?? new PlainRunReader();
            t_pooled = null;
            reader._resolveFont = resolveFont;
            reader._decode = decode;
            reader._measure = measure;
            return reader;
        }

        internal static void Return(PlainRunReader? reader) {
            if (reader is null) return;
            for (int index = 0; index < reader._fontCount; index++) reader._fonts[index].Reset();
            if (reader._fonts.Count > MaximumPooledFonts) reader._fonts.RemoveRange(MaximumPooledFonts, reader._fonts.Count - MaximumPooledFonts);
            if (reader._characters.Length > MaximumPooledCharacters) reader._characters = new char[128];
            reader._fontCount = 0;
            reader._current = null;
            reader._resolveFont = null!;
            reader._decode = null!;
            reader._measure = null!;
            t_pooled = reader;
        }

        internal PdfFontResource Font => _current!.Resource!;
        /// <summary>Characters of the last run before edge and repeated whitespace is removed.</summary>
        internal int Length => _length;
        internal bool StartsWithSpace { get; private set; }
        internal bool EndsWithSpace { get; private set; }
        /// <summary>True when the last run has two or more glyphs, one text element each, and keeps every element.</summary>
        internal bool GlyphsAreTextElements { get; private set; }

        /// <summary>Reads one run, or returns false without a side effect when the complete path must read it.</summary>
        internal bool TryRead(string fontName, byte[] bytes, double[]? kerningAfterByte, int maximumCharacters,
            double size, double characterSpacing, double wordSpacing, double horizontalScale, Action? cancellationCheck,
            out string text, out double advance) {
            text = string.Empty;
            advance = 0D;
            PlainFont font = _current is { } current && ReferenceEquals(current.Name, fontName) ? current : SelectFont(fontName);
            int step = font.CodeLength;
            if (step == 0 || step == 2 && (bytes.Length & 1) != 0) return false;

            PlainGlyph[] oneByteGlyphs = font.OneByteGlyphs;
            char[] characters = _characters;
            int length = 0;
            bool singleElements = true;
            double total = 0D;
            for (int index = 0; index < bytes.Length; index += step) {
                if ((index & 1023) == 0) cancellationCheck?.Invoke();
                PlainGlyph glyph;
                if (step == 1) {
                    glyph = oneByteGlyphs[bytes[index]];
                    if (glyph.Text is null) glyph = ReadOneByteGlyph(font, bytes[index]);
                } else {
                    glyph = ReadTwoByteGlyph(font, bytes[index], bytes[index + 1]);
                }
                string glyphText = glyph.Text!;
                // An empty entry marks a code this path does not read.
                if (glyphText.Length == 0) return false;
                // Without a declared width in either of the first two codes the bytes can be one two-byte code.
                if (step == 1 && index == 1 && glyph.Width <= 0D && oneByteGlyphs[bytes[0]].Width <= 0D) return false;
                if (length + glyphText.Length > maximumCharacters) return false;
                if (length + glyphText.Length > characters.Length) {
                    Array.Resize(ref characters, Math.Max(characters.Length * 2, length + glyphText.Length));
                    _characters = characters;
                }
                if (glyphText.Length == 1) {
                    characters[length++] = glyphText[0];
                } else {
                    glyphText.CopyTo(0, characters, length, glyphText.Length);
                    length += glyphText.Length;
                    singleElements &= OfficeTextElements.Count(glyphText) == 1;
                }
                double glyphAdvance = (glyph.Width / 1000.0) * size + characterSpacing + (step == 1 && bytes[index] == 0x20 ? wordSpacing : 0D);
                total += (kerningAfterByte is null ? glyphAdvance : glyphAdvance + kerningAfterByte[index + step - 1]) * horizontalScale;
            }

            if (!TryCreateText(characters, length, out text, out int highest)) return false;
            _length = length;
            StartsWithSpace = char.IsWhiteSpace(characters[0]);
            EndsWithSpace = char.IsWhiteSpace(characters[length - 1]);
            // Only right-to-left text is read against its paint direction, and none is below Hebrew.
            int glyphCount = bytes.Length / step;
            GlyphsAreTextElements = highest >= 0x590 && glyphCount >= 2 && singleElements && glyphCount == OfficeTextElements.Count(text);
            advance = total;
            return true;
        }

        // The run's text with edge whitespace removed and repeated whitespace joined, as NormalizeShatteredSpan leaves it.
        private static bool TryCreateText(char[] characters, int length, out string text, out int highest) {
            text = string.Empty;
            highest = 0;
            bool collapse = false;
            bool afterSpace = false;
            int start = 0;
            int end = 0;
            for (int index = 0; index < length; index++) {
                char character = characters[index];
                if (character > highest) highest = character;
                if (!char.IsWhiteSpace(character)) {
                    if (end == 0) start = index;
                    end = index + 1;
                    afterSpace = false;
                    continue;
                }
                // Embedded line breaks carry layout evidence of their own.
                if (character is '\n' or '\r' or '\u2028' or '\u2029') return false;
                if (end > 0 && (afterSpace || character != ' ')) collapse = true;
                afterSpace = true;
            }
            if (end == 0) {
                text = " ";
                return true;
            }
            text = new string(characters, start, end - start);
            if (collapse) text = TextLayoutEngine.CollapseWhitespace(text);
            return true;
        }

        private PlainFont SelectFont(string fontName) {
            for (int index = 0; index < _fontCount; index++) {
                PlainFont known = _fonts[index];
                if (string.Equals(known.Name, fontName, StringComparison.Ordinal)) {
                    known.Name = fontName;
                    return _current = known;
                }
            }
            if (_fontCount == _fonts.Count) _fonts.Add(new PlainFont());
            PlainFont font = _fonts[_fontCount++];
            font.Name = fontName;
            font.Resource = _resolveFont(fontName);
            font.CodeLength = font.Resource is null ? 0 : ResourceResolver.GetIndependentCodeLength(font.Resource);
            if (font.CodeLength == 1 && font.OneByteGlyphs.Length == 0) font.OneByteGlyphs = new PlainGlyph[256];
            return _current = font;
        }

        private PlainGlyph ReadOneByteGlyph(PlainFont font, byte code) {
            _oneByteCode[0] = code;
            return font.OneByteGlyphs[code] = ReadGlyph(font, _oneByteCode);
        }

        private PlainGlyph ReadTwoByteGlyph(PlainFont font, byte first, byte second) {
            Dictionary<int, PlainGlyph> glyphs = font.TwoByteGlyphs ??= new Dictionary<int, PlainGlyph>();
            int key = (first << 8) | second;
            if (glyphs.TryGetValue(key, out PlainGlyph glyph)) return glyph;
            _twoByteCode[0] = first;
            _twoByteCode[1] = second;
            glyph = ReadGlyph(font, _twoByteCode);
            if (glyphs.Count < MaximumTwoByteGlyphsPerFont) glyphs.Add(key, glyph);
            return glyph;
        }

        private PlainGlyph ReadGlyph(PlainFont font, byte[] code) {
            var glyph = new PlainGlyph { Text = string.Empty };
            try {
                string? decoded = _decode(font.Name, code, PdfReadLimits.DefaultMaxDecodedTextCharacters);
                if (string.IsNullOrEmpty(decoded) || decoded!.Contains('\0')) return glyph;
                double width = _measure(font.Name, code);
                glyph.Text = NormalizeDecodedGlyphText(decoded);
                glyph.Width = width;
            } catch (Exception exception) when (exception is PdfUnsupportedTextMappingException or OfficeLimitExceededException) {
                // The complete path decides what an unreadable code means and reports it.
            }
            return glyph;
        }
    }

    // Buffers one parse fills and empties. A thread keeps one set for its next page; nested parses use their own.
    private sealed class ParseBuffers {
        private const int MaximumPooledGlyphs = 1024;
        private const int MaximumPooledTextCharacters = 4096;

        [ThreadStatic] private static ParseBuffers? t_pooled;

        internal readonly List<double> RunAdvances = new List<double>();
        internal readonly List<int> RunGlyphCharacterLengths = new List<int>();
        internal readonly List<byte[]> RunGlyphBytes = new List<byte[]>();
        internal readonly List<double> RunGlyphPaintedAdvances = new List<double>();
        internal readonly List<string> RunGlyphLogicalTexts = new List<string>();
        internal readonly StringBuilder RunText = new StringBuilder();
        internal readonly PdfContentOperands Operands = new PdfContentOperands();
        internal readonly PdfPaintColorSelectionCache Colors = new PdfPaintColorSelectionCache();
        internal readonly TextGraphicsStateStack GraphicsStates = new TextGraphicsStateStack();

        internal static ParseBuffers Rent() {
            ParseBuffers buffers = t_pooled ?? new ParseBuffers();
            t_pooled = null;
            return buffers;
        }

        internal static void Return(ParseBuffers buffers) {
            if (Math.Max(buffers.RunAdvances.Capacity, buffers.RunGlyphBytes.Capacity) > MaximumPooledGlyphs ||
                buffers.RunText.Capacity > MaximumPooledTextCharacters || !buffers.Operands.IsSmall || !buffers.GraphicsStates.IsSmall) return;
            buffers.RunAdvances.Clear();
            buffers.RunGlyphCharacterLengths.Clear();
            buffers.RunGlyphBytes.Clear();
            buffers.RunGlyphPaintedAdvances.Clear();
            buffers.RunGlyphLogicalTexts.Clear();
            buffers.RunText.Clear();
            buffers.Operands.Clear();
            buffers.GraphicsStates.Clear();
            buffers.Colors.Clear();
            t_pooled = buffers;
        }
    }

    // Text of one code and its advance; no text while the code is unread, and empty text for a code left to the complete path.
    private struct PlainGlyph {
        internal string? Text;
        internal double Width;
    }

    private sealed class PlainFont {
        private const int MaximumPooledGlyphs = 1024;

        internal string Name = string.Empty;
        internal PdfFontResource? Resource;
        internal int CodeLength;
        internal PlainGlyph[] OneByteGlyphs = Array.Empty<PlainGlyph>();
        internal Dictionary<int, PlainGlyph>? TwoByteGlyphs;

        internal void Reset() {
            if (CodeLength == 1) Array.Clear(OneByteGlyphs, 0, OneByteGlyphs.Length);
            if (TwoByteGlyphs is { Count: > 0 } glyphs) {
                if (glyphs.Count > MaximumPooledGlyphs) TwoByteGlyphs = null;
                else glyphs.Clear();
            }
            Name = string.Empty;
            Resource = null;
            CodeLength = 0;
        }
    }
}
