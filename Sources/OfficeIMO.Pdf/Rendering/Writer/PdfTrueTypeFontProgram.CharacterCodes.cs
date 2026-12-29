namespace OfficeIMO.Pdf;

internal sealed partial class PdfTrueTypeFontProgram {
    // CIDs are glyph ids. Pins keep each emitted glyph's ToUnicode entry deterministic, and
    // alias codes (glyph count + scalar) keep characters that share a nominal glyph distinct.
    internal IPdfGlyphTextPinner TextPinner => _textPins;

    /// <summary>Sets the grid this document's glyphs snap to when painted.</summary>
    internal PdfTrueTypeFontProgram WithTextPlacement(PdfTextPlacement? placement) {
        _textPins.TextPlacement = placement;
        _textPins.LayoutMetrics = _fontUnitLayoutMetrics;
        return this;
    }

    internal IReadOnlyList<(int CharacterCode, int GlyphId, string UnicodeText)> GetAliasCharacterMappings() => _textPins.GetAliases();

    internal IReadOnlyList<(int CharacterCode, string UnicodeText)> GetCharacterCodeToUnicodeMappings() {
        var result = new List<(int, string)>(GetGlyphToUnicodeMappings());
        foreach (var alias in _textPins.GetAliases()) result.Add((alias.Code, alias.UnicodeText));
        return result;
    }

    internal void MergeTextPinsFrom(PdfTrueTypeFontProgram source) {
        if (ReferenceEquals(this, source)) return;
        if (!ReferenceEquals(_subsetFontFingerprint, source._subsetFontFingerprint) &&
            !_subsetFontFingerprint.Value.Equals(source._subsetFontFingerprint.Value))
            throw new InvalidOperationException("Glyph text pins can only be merged for the same TrueType font program.");
        _textPins.MergeFrom(source._textPins);
        KeyValuePair<int, string>[] clusterText = source.SnapshotClusterGlyphText();
        if (clusterText.Length == 0) return;
        lock (_usageLock) {
            foreach (KeyValuePair<int, string> entry in clusterText) RecordClusterGlyphTextHoldingLock(entry.Key, entry.Value);
        }
    }

    /// <summary>BaseFont and FontName of the embedded program: subset-tagged once glyphs are renumbered.</summary>
    internal string SubsetFontName {
        get {
            int[]? glyphOrder = GetCompactSubsetGlyphOrder();
            // The program's fingerprint is the SHA-256 of these bytes; rehashing a large
            // fallback font for every subset name dominated small documents.
            return glyphOrder == null ? FontName : PdfSubsetTag.ApplyWithFontHash(FontName, glyphOrder, _subsetFontFingerprint.Value.ToHashBytes());
        }
    }

    // Maps painted CIDs (glyph ids and alias codes) into the renumbered subset program.
    internal byte[]? BuildCidToGlyphMap() {
        IReadOnlyList<(int Code, int GlyphId, string UnicodeText)> aliases = _textPins.GetAliases();
        int[]? glyphOrder = GetCompactSubsetGlyphOrder();
        if (aliases.Count == 0 && glyphOrder == null) return null;
        var subsetGlyphIds = new Dictionary<int, int>();
        if (glyphOrder != null) {
            for (int index = 0; index < glyphOrder.Length; index++) subsetGlyphIds[glyphOrder[index]] = index;
        }
        int Subset(int glyphId) => glyphOrder == null ? glyphId : subsetGlyphIds.TryGetValue(glyphId, out int mapped) ? mapped : 0;

        IReadOnlyList<int> usedGlyphIds = GetUsedGlyphIds();
        int maximumCode = 0;
        bool identity = aliases.Count == 0;
        foreach (int glyphId in usedGlyphIds) {
            maximumCode = Math.Max(maximumCode, glyphId);
            identity &= Subset(glyphId) == glyphId;
        }
        if (identity) return null;
        foreach (var alias in aliases) maximumCode = Math.Max(maximumCode, alias.Code);
        // Unused entries stay zero, keeping large-font maps sparse and compressible.
        var map = new byte[(maximumCode + 1) * 2];
        foreach (int glyphId in usedGlyphIds) {
            if (glyphId >= 0 && glyphId < GlyphCount) WriteCidGlyph(map, glyphId, Subset(glyphId));
        }
        foreach (var alias in aliases) WriteCidGlyph(map, alias.Code, Subset(alias.GlyphId));
        return map;
    }

    private static void WriteCidGlyph(byte[] map, int characterCode, int glyphId) {
        map[characterCode * 2] = (byte)(glyphId >> 8);
        map[characterCode * 2 + 1] = (byte)glyphId;
    }
}
