using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfOpenTypeCffFontProgram {
    private static readonly HashSet<string> CompactOpenTypeCffTables = new HashSet<string>(StringComparer.Ordinal) {
        "CFF ",
        "OS/2",
        "cmap",
        "head",
        "hhea",
        "hmtx",
        "maxp",
        "name",
        "post"
    };

    private static readonly string[] CidKeyedCffTables = { "CFF " };

    private static readonly HashSet<string> OpenTypeLayoutTables = new HashSet<string>(StringComparer.Ordinal) {
        "BASE",
        "GDEF",
        "GPOS",
        "GSUB",
        "JSTF",
        "MATH"
    };

    internal byte[] BuildCompactOpenTypeFontFile() =>
        BuildCompactOpenTypeFontFilePlan().Data;

    /// <summary>Plans the embedded font file.</summary>
    /// <param name="allowCidKeyedCff">
    /// True to prefer a compact CID-keyed bare CFF program (<c>CIDFontType0C</c>) holding only the used glyphs,
    /// falling back to the OpenType wrapper when the charstrings cannot be proven complete.
    /// </param>
    /// <param name="requireBareCff">True to use the bare program even when it is not smaller, for files below PDF 1.6.</param>
    internal PdfOpenTypeCffCompactFontFile BuildCompactOpenTypeFontFilePlan(bool allowCidKeyedCff = false, bool requireBareCff = false) {
        if (_instanceSource != null) {
            IReadOnlyList<int> instanceGlyphs = GetUsedGlyphIds();
            PdfOpenTypeCffFontProgram instance = Parse(_instanceSource.BuildInstanceWithGlyphs(instanceGlyphs), FontName);
            foreach (int glyph in instanceGlyphs) instance.RecordGlyphUsage(glyph, string.Empty);
            return instance.BuildCompactOpenTypeFontFilePlan(allowCidKeyedCff, requireBareCff);
        }
        if (SubsettingForbidden) return BuildWholeOpenTypeFontFilePlan();
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);
        IReadOnlyList<int> usedGlyphIds = GetUsedGlyphIds();
        OfficeCffCharStringSubset? charStringSubset = null;
        if (allowCidKeyedCff && _tables.TryGetValue("CFF ", out TableRecord cffTable)) {
            byte[] cff = CopyTableData(cffTable);
            OfficeCffCharStringSubset? cidSubset = OfficeCffCidSubsetter.TryCreate(cff, usedGlyphIds, GlyphCount, allowAllGlyphs: requireBareCff);
            if (cidSubset != null && (requireBareCff || cidSubset.Data.Length < cff.Length)) {
                string[] sourceTables = _tables.Keys.OrderBy(tag => tag, StringComparer.Ordinal).ToArray();
                string[] droppedTables = sourceTables.Where(tag => !string.Equals(tag, "CFF ", StringComparison.Ordinal)).ToArray();
                return new PdfOpenTypeCffCompactFontFile(
                    cidSubset.Data,
                    isCompact: true,
                    sourceTables,
                    CidKeyedCffTables,
                    droppedTables,
                    droppedTables.Where(tag => OpenTypeLayoutTables.Contains(tag)).ToArray(),
                    cidSubset,
                    PdfOpenTypeCffCompactFontFile.CidFontType0CSubtype);
            }
        }
        foreach (KeyValuePair<string, TableRecord> table in _tables.OrderBy(entry => entry.Key, StringComparer.Ordinal)) {
            if (!CompactOpenTypeCffTables.Contains(table.Key)) {
                continue;
            }

            byte[] content = CopyTableData(table.Value);
            if (string.Equals(table.Key, "CFF ", StringComparison.Ordinal)) {
                charStringSubset = OfficeCffCharStringSubsetter.Create(content, usedGlyphIds, GlyphCount);
                content = charStringSubset.Data;
            }

            tables[table.Key] = content;
        }

        string[] originalTables = _tables.Keys.OrderBy(tag => tag, StringComparer.Ordinal).ToArray();
        string[] embeddedTables = tables.Keys.ToArray();
        string[] removedTables = originalTables.Except(embeddedTables, StringComparer.Ordinal).ToArray();
        string[] removedLayoutTables = removedTables.Where(table => OpenTypeLayoutTables.Contains(table)).ToArray();
        if (!CompactOpenTypeCffTables.IsSubsetOf(tables.Keys)) {
            return BuildWholeOpenTypeFontFilePlan(charStringSubset);
        }

        byte[] compact = OfficeTrueTypeFont.WriteFontFile(tables, unchecked((int)OpenTypeCffScalerType));
        if (compact.Length < _data.Length || (compact.Length == _data.Length && charStringSubset?.IsSubset == true)) {
            return new PdfOpenTypeCffCompactFontFile(
                compact,
                isCompact: compact.Length < _data.Length,
                originalTables,
                embeddedTables,
                removedTables,
                removedLayoutTables,
                charStringSubset);
        }

        return BuildWholeOpenTypeFontFilePlan(charStringSubset);
    }

    private PdfOpenTypeCffCompactFontFile BuildWholeOpenTypeFontFilePlan(OfficeCffCharStringSubset? attemptedSubset = null) {
        string[] originalTables = _tables.Keys.OrderBy(tag => tag, StringComparer.Ordinal).ToArray();
        return new PdfOpenTypeCffCompactFontFile(
            _data.ToArray(),
            isCompact: false,
            originalTables,
            originalTables,
            Array.Empty<string>(),
            Array.Empty<string>(),
            charStringSubset: attemptedSubset?.IsSubset == false ? attemptedSubset : null);
    }

    private byte[] CopyTableData(TableRecord table) {
        var bytes = new byte[table.Length];
        Buffer.BlockCopy(_data, table.Offset, bytes, 0, table.Length);
        return bytes;
    }
}

internal sealed class PdfOpenTypeCffCompactFontFile {
    public PdfOpenTypeCffCompactFontFile(
        byte[] data,
        bool isCompact,
        IReadOnlyList<string> originalTables,
        IReadOnlyList<string> embeddedTables,
        IReadOnlyList<string> removedTables,
        IReadOnlyList<string> removedLayoutTables,
        OfficeCffCharStringSubset? charStringSubset,
        string fontFileSubtype = OpenTypeSubtype) {
        Data = data ?? throw new ArgumentNullException(nameof(data));
        FontFileSubtype = fontFileSubtype;
        IsCompact = isCompact;
        OriginalTables = originalTables?.ToArray() ?? throw new ArgumentNullException(nameof(originalTables));
        EmbeddedTables = embeddedTables?.ToArray() ?? throw new ArgumentNullException(nameof(embeddedTables));
        RemovedTables = removedTables?.ToArray() ?? throw new ArgumentNullException(nameof(removedTables));
        RemovedLayoutTables = removedLayoutTables?.ToArray() ?? throw new ArgumentNullException(nameof(removedLayoutTables));
        CharStringSubset = charStringSubset;
    }

    public byte[] Data { get; }
    public bool IsCompact { get; }
    public IReadOnlyList<string> OriginalTables { get; }
    public IReadOnlyList<string> EmbeddedTables { get; }
    public IReadOnlyList<string> RemovedTables { get; }
    public IReadOnlyList<string> RemovedLayoutTables { get; }
    public OfficeCffCharStringSubset? CharStringSubset { get; }

    /// <summary>The <c>/FontFile3</c> subtype: <c>OpenType</c>, or <c>CIDFontType0C</c> for a bare CID-keyed CFF program.</summary>
    public string FontFileSubtype { get; }

    internal const string OpenTypeSubtype = "OpenType";
    internal const string CidFontType0CSubtype = "CIDFontType0C";
}
