using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Chooses composite-font character codes whose ToUnicode entries carry the source text.</summary>
internal interface IPdfGlyphTextPinner {
    /// <summary>
    /// Returns true with the character code to paint when its final ToUnicode entry will be exactly
    /// <paramref name="unicodeText"/>. Otherwise the caller must describe the glyph through ActualText.
    /// </summary>
    bool TryResolveCode(int glyphId, string unicodeText, out int code);

    /// <summary>The grid this font's painted glyphs snap to, if any.</summary>
    PdfTextPlacement? TextPlacement { get; }

    /// <summary>The glyph's own advance in thousandths of the font size, before the rounding of <paramref name="encodedWidth"/>.</summary>
    double GetDesignWidth1000(int glyphId, int encodedWidth);
}

/// <summary>
/// Deterministic per-document ToUnicode ownership for a composite font whose CIDs are glyph ids.
/// </summary>
/// <remarks>
/// A glyph reachable through the font cmap maps to its lowest printable scalar (logical Arabic,
/// decomposed Latin ligature), independent of usage order. Other glyphs retain ActualText unless right-to-left text
/// proves an exact joining-form mapping. Ligatures retain ActualText so independent contexts cannot assign conflicting meanings. When fonts map several characters to one glyph, every other
/// character can use an alias code (glyph count + scalar) whose CIDToGIDMap entry selects that
/// nominal glyph. Codes are a pure function of the character, so independent document contexts
/// that share one font resource never disagree.
/// </remarks>
internal sealed class PdfGlyphTextPins : IPdfGlyphTextPinner {
    private readonly PdfCanonicalGlyphText _canonical;
    private readonly int _glyphCount;
    private readonly bool _allowAliases;
    // A glyph's pin never changes once set (until Clear), so the common "already pinned to this text" check
    // runs without the lock; choosing a pin or an alias still takes it.
    private readonly System.Collections.Concurrent.ConcurrentDictionary<int, string> _pins = new(concurrencyLevel: 4, capacity: 31);
    private readonly SortedDictionary<int, int> _aliases = new();
    private readonly object _lock = new();

    internal PdfGlyphTextPins(PdfCanonicalGlyphText canonical, int glyphCount, bool allowAliases) {
        _canonical = canonical ?? throw new ArgumentNullException(nameof(canonical));
        _glyphCount = glyphCount;
        _allowAliases = allowAliases;
    }

    public PdfTextPlacement? TextPlacement { get; set; }

    internal PdfFontUnitLayoutMetrics? LayoutMetrics { get; set; }

    public double GetDesignWidth1000(int glyphId, int encodedWidth) => LayoutMetrics?.GetNominalWidth1000(glyphId) ?? encodedWidth;

    public bool TryResolveCode(int glyphId, string unicodeText, out int code) {
        code = glyphId;
        if (glyphId <= 0 || string.IsNullOrEmpty(unicodeText)) return false;
        unicodeText = OfficeArabicTextShaper.ToLogicalText(unicodeText);
        // Joining forms pinned for right-to-left text must not change how other
        // text uses ActualText, even with the same font.
        if (!_canonical.TryGet(glyphId, out string canonical)) return false;
        // The source text of a symbol font is a character code; the glyph's own character says what is painted.
        // A non-breaking space is no code: it borrows the space's glyph and stays what it is.
        if (_canonical.IsSymbol(glyphId) && unicodeText != "\u00A0") return true;
        if (_pins.TryGetValue(glyphId, out string? published) && string.Equals(published, unicodeText, StringComparison.Ordinal)) return true;
        lock (_lock) {
            if (!_pins.TryGetValue(glyphId, out string? pinned)) {
                pinned = canonical;
                _pins.TryAdd(glyphId, pinned);
            }
            if (string.Equals(pinned, unicodeText, StringComparison.Ordinal)) return true;
            if (!_allowAliases || !TryGetSingleScalar(unicodeText, out int scalar) ||
                !_canonical.IsNominalGlyph(scalar, glyphId) || (long)_glyphCount + scalar > 0xFFFF) return false;
            code = _glyphCount + scalar;
            _aliases[code] = glyphId;
            return true;
        }
    }

    // A joining form need not have its own cmap entry. Require an unambiguous
    // font-wide mapping before using its glyph id as a character code. Document
    // forks must agree even if they encounter different words first.
    internal bool CanMapDirectionalLetter(int glyphId, string letter) =>
        glyphId > 0 && (_canonical.TryGet(glyphId, out string nominal)
            ? nominal == letter
            : _canonical.IsJoiningForm(glyphId, letter));

    // Only the chosen commands publish pins. A failed line probe is read-only.
    internal sealed class DirectionalLetters : IPdfGlyphTextPinner {
        private readonly PdfGlyphTextPins _font;

        internal DirectionalLetters(PdfGlyphTextPins font) => _font = font;

        public PdfTextPlacement? TextPlacement => _font.TextPlacement;

        public double GetDesignWidth1000(int glyphId, int encodedWidth) => _font.GetDesignWidth1000(glyphId, encodedWidth);

        public bool TryResolveCode(int glyphId, string unicodeText, out int code) {
            code = glyphId;
            return _font.CanMapDirectionalLetter(glyphId, unicodeText) &&
                _font._pins.GetOrAdd(glyphId, unicodeText) == unicodeText || _font.TryResolveCode(glyphId, unicodeText, out code);
        }
    }

    internal bool TryGetPinned(int glyphId, out string unicodeText) {
        if (_pins.TryGetValue(glyphId, out string? pinned)) {
            unicodeText = pinned;
            return true;
        }
        unicodeText = string.Empty;
        return false;
    }

    internal IReadOnlyList<(int Code, int GlyphId, string UnicodeText)> GetAliases() {
        lock (_lock) {
            var result = new List<(int, int, string)>(_aliases.Count);
            foreach (KeyValuePair<int, int> alias in _aliases)
                result.Add((alias.Key, alias.Value, OfficeArabicTextShaper.ToLogicalText(char.ConvertFromUtf32(alias.Key - _glyphCount))));
            return result;
        }
    }

    // Snapshot first: option-context merges must not hold two pin locks in opposing order.
    internal void MergeFrom(PdfGlyphTextPins other) {
        if (ReferenceEquals(this, other)) return;
        KeyValuePair<int, string>[] pins;
        KeyValuePair<int, int>[] aliases;
        lock (other._lock) {
            pins = other._pins.ToArray();
            aliases = other._aliases.ToArray();
        }
        lock (_lock) {
            foreach (KeyValuePair<int, string> pin in pins) {
                _pins.TryAdd(pin.Key, pin.Value);
            }
            foreach (KeyValuePair<int, int> alias in aliases) _aliases[alias.Key] = alias.Value;
        }
    }

    internal void Clear() {
        lock (_lock) {
            _pins.Clear();
            _aliases.Clear();
        }
    }

    private static bool TryGetSingleScalar(string text, out int scalar) {
        scalar = 0;
        if (text.Length == 1 && !char.IsSurrogate(text[0])) scalar = text[0];
        else if (text.Length == 2 && char.IsSurrogatePair(text[0], text[1])) scalar = char.ConvertToUtf32(text[0], text[1]);
        else return false;
        return true;
    }
}

/// <summary>Immutable glyph-to-text map derived from a font cmap, shared by document forks.</summary>
internal sealed class PdfCanonicalGlyphText {
    private readonly Dictionary<int, int> _cmap;
    private Dictionary<int, string>? _texts;
    private readonly string? _symbolEncoding;
    private readonly HashSet<int> _symbols = new();
    private readonly object _lock = new();

    private readonly Lazy<Dictionary<int, string>>? _joiningForms;

    internal PdfCanonicalGlyphText(Dictionary<int, int> cmap, PdfTrueTypeFontProgram? font = null, string? symbolEncoding = null) {
        _cmap = cmap ?? throw new ArgumentNullException(nameof(cmap));
        _symbolEncoding = symbolEncoding;
        if (font != null) _joiningForms = new Lazy<Dictionary<int, string>>(() => BuildJoiningForms(font));
    }

    internal bool IsJoiningForm(int glyphId, string text) =>
        _joiningForms != null && text.Length == 1 && text[0] is >= '\u0620' and <= '\u06ff' &&
        _joiningForms.Value.TryGetValue(glyphId, out string? mapped) && mapped == text;

    // Shape isolated, initial, medial and final positions once per font. Only
    // single-letter substitutions that agree in every position qualify. This
    // bounded proof uses the built-in shaper without recording font usage.
    private Dictionary<int, string> BuildJoiningForms(PdfTrueTypeFontProgram font) {
        var letters = new System.Text.StringBuilder();
        for (int scalar = 0x620; scalar <= 0x6ff; scalar++) {
            if (!_cmap.ContainsKey(scalar) || !OfficeArabicTextShaper.TryGetContextualPresentationScalar(scalar, null, out _)) continue;
            letters.Append((char)scalar).Append(' ').Append((char)scalar, 3).Append(' ');
        }
        var result = new Dictionary<int, string>();
        if (letters.Length == 0 || !_cmap.ContainsKey(' ')) return result;
        var options = PdfTextShapingOptions.ForDiagnostics(string.Empty, font.FontName, PdfTextShapingMode.OpenTypeLigatures);
        if (!PdfExternalTextShaper.TryShapeText(letters.ToString(), font, options, out PdfGlyphRun run)) return result;
        foreach (var glyph in run.Glyphs) {
            string value = glyph.UnicodeText;
            if (value.Length != 1 || result.TryGetValue(glyph.GlyphId, out string? existing) && existing != value)
                value = string.Empty;
            result[glyph.GlyphId] = value;
        }
        return result;
    }

    internal bool IsNominalGlyph(int scalar, int glyphId) =>
        _cmap.TryGetValue(scalar, out int mapped) && mapped == glyphId;

    /// <summary>Whether the glyph's text comes from the built-in encoding of a symbol font. Valid after <see cref="TryGet"/>.</summary>
    internal bool IsSymbol(int glyphId) => _symbols.Contains(glyphId);

    internal bool TryGet(int glyphId, out string text) {
        Dictionary<int, string> texts = _texts ?? Build();
        if (texts.TryGetValue(glyphId, out string? value)) {
            text = value;
            return true;
        }
        text = string.Empty;
        return false;
    }

    private Dictionary<int, string> Build() {
        lock (_lock) {
            if (_texts != null) return _texts;
            var lowest = new Dictionary<int, int>(); // preferred scalar per glyph
            foreach (KeyValuePair<int, int> entry in _cmap) {
                if (entry.Value <= 0 || !IsTextScalar(entry.Key)) continue;
                if (!lowest.TryGetValue(entry.Value, out int scalar) || Prefer(entry.Key, scalar)) lowest[entry.Value] = entry.Key;
            }
            var texts = new Dictionary<int, string>(lowest.Count);
            foreach (KeyValuePair<int, int> entry in lowest) texts.Add(entry.Key, ToSourceText(entry.Value));
            if (_symbolEncoding != null) {
                for (int code = 0xFF; code >= 0x20; code--) {
                    if (!_cmap.TryGetValue(0xF000 + code, out int glyphId) && !_cmap.TryGetValue(code, out glyphId) || glyphId <= 0) continue;
                    string symbol = PdfSymbolicFontEncoding.GetCharacter(_symbolEncoding, code);
                    if (symbol.Length == 0) continue;
                    texts[glyphId] = symbol;
                    _symbols.Add(glyphId);
                }
            }
            _texts = texts;
            return texts;
        }
    }

    // Ordinary characters win over presentation forms; Arabic Presentation Forms-B (the base letters)
    // win over Forms-A (extended and language-specific letters), so a shared yeh glyph reads as U+064A.
    private static bool Prefer(int candidate, int current) {
        int candidateRank = PresentationRank(candidate), currentRank = PresentationRank(current);
        return candidateRank != currentRank ? candidateRank < currentRank : candidate < current;
    }

    private static int PresentationRank(int scalar) =>
        scalar >= 0xFE70 && scalar <= 0xFEFF ? 1 : scalar >= 0xFB00 && scalar <= 0xFDFF ? 2 : 0;

    // Presentation forms describe how text is drawn; extraction should recover the source letters.
    private static string ToSourceText(int scalar) {
        // These seven Unicode compatibility decompositions are fixed. FormKD is unavailable
        // in browser globalization and must not make an otherwise usable font fail to load.
        return scalar switch {
            0xFB00 => "ff",
            0xFB01 => "fi",
            0xFB02 => "fl",
            0xFB03 => "ffi",
            0xFB04 => "ffl",
            0xFB05 or 0xFB06 => "st",
            _ => OfficeArabicTextShaper.ToLogicalText(char.ConvertFromUtf32(scalar))
        };
    }

    private static bool IsTextScalar(int scalar) =>
        scalar >= 0x20 && !(scalar >= 0x7F && scalar <= 0x9F) && !(scalar >= 0xD800 && scalar <= 0xDFFF) &&
        (scalar & 0xFFFE) != 0xFFFE && !(scalar >= 0xFDD0 && scalar <= 0xFDEF) && scalar <= 0x10FFFF &&
        scalar != 0x00AD && !(scalar >= 0x200B && scalar <= 0x200F) && !(scalar >= 0x2028 && scalar <= 0x202E) &&
        !(scalar >= 0x2060 && scalar <= 0x206F) && scalar != 0xFEFF && !(scalar >= 0xFE00 && scalar <= 0xFE0F);
}
