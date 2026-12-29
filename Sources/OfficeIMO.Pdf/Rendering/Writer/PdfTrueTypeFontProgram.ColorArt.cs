using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfTrueTypeFontProgram {
    private const int MaximumColorGlyphPoints = 4_000_000;
    private const int MaximumCachedColorGlyphs = 4096;

    // Shared by every document fork of this program: the Core reader of a large emoji font is parsed once.
    private readonly Lazy<ColorGlyphSource> _colorGlyphSource;

    // The instance of a variable font is known by the array that the font wrote, not by a copy of it.
    private static Lazy<ColorGlyphSource> CreateColorGlyphSource(byte[] source, byte[] data, IReadOnlyDictionary<int, int> cmap) {
        OfficeTrueTypeFont.TryGetStaticFontSource(source, out OfficeTrueTypeFont? instance);
        return new(() => new ColorGlyphSource(data, instance, cmap), LazyThreadSafetyMode.ExecutionAndPublication);
    }

    // COLR layers, glyph pictures and unreadable color artwork come from the Core reader of the same font bytes,
    // or from the variable font that wrote them, which has the outlines.
    private sealed class ColorGlyphSource {
        private readonly Dictionary<(int Glyph, string? Palette), PdfColorGlyphArt?> _art = new();

        private readonly Lazy<OfficeTrueTypeFont?> _outlineProgram;
        private readonly Dictionary<int, PdfColorGlyphArt> _outlines = new();

        internal ColorGlyphSource(byte[] data, OfficeTrueTypeFont? instance, IReadOnlyDictionary<int, int> cmap) {
            _outlineProgram = new(() => Program ?? instance ?? OfficeTrueTypeFont.LoadOrNull(data), LazyThreadSafetyMode.ExecutionAndPublication);
            if (instance != null) {
                if (instance.HasPaintedColorGlyphs || instance.HasUnreadColorTable) Program = instance;
            } else if (HasAnyTable(data, "COLR", "CBDT", "sbix", "SVG ")) {
                Program = OfficeTrueTypeFont.LoadOrNull(data);
            }
            if (Program == null) return;
            BlankGlyphs = new HashSet<int>();
            foreach (KeyValuePair<int, int> mapping in cmap) {
                if (mapping.Value > 0 && (OfficeManagedTextShaper.IsNonPaintingControl(mapping.Key)
                    || mapping.Key <= char.MaxValue && char.IsWhiteSpace((char)mapping.Key))) BlankGlyphs.Add(mapping.Value);
            }
        }

        internal OfficeTrueTypeFont? Program { get; }

        /// <summary>Glyphs that whitespace and nonpainting controls map to: blank by design.</summary>
        internal HashSet<int>? BlankGlyphs { get; }

        internal bool HasPaintedArt => Program?.HasPaintedColorGlyphs == true;

        internal PdfColorGlyphArt? GetColorArt(int glyphId, string? palette) {
            (int, string?) key = (glyphId, palette);
            lock (_art) {
                if (_art.TryGetValue(key, out PdfColorGlyphArt? cached)) return cached;
            }
            PdfColorGlyphArt? art = null;
            OfficeTrueTypeFont program = Program!;
            if (GetLayerArt(glyphId, palette, flattenGraph: false) is { } layers) {
                art = layers;
            } else if (program.TryGetBitmapGlyph(glyphId, palette, OfficeColor.Black, out _)) {
                art = new PdfColorGlyphArt(program.UnitsPerEm, Array.Empty<PdfColorGlyphLayer>(), fill =>
                    program.TryGetBitmapGlyph(glyphId, palette, fill, out OfficeBitmapGlyphImage? image) ? image : null,
                    flattened: () => GetLayerArt(glyphId, palette, flattenGraph: true));
            }
            lock (_art) {
                if (_art.Count >= MaximumCachedColorGlyphs) _art.Clear();
                _art[key] = art;
            }
            return art;
        }

        /// <summary>Returns the glyph's COLR artwork as filled layers, or null when it has none.</summary>
        internal PdfColorGlyphArt? GetLayerArt(int glyphId, string? palette, bool flattenGraph) {
            OfficeTrueTypeFont program = Program!;
            return program.TryGetGlyphColorLayers(glyphId, palette, OfficeColor.Black, MaximumColorGlyphPoints, default, out var layers, flattenGraph)
                ? new PdfColorGlyphArt(program.UnitsPerEm, layers.Select(layer =>
                    new PdfColorGlyphLayer(PdfColorGlyphArt.ToPathOperators(layer.Contours), layer.Color, layer.Foreground)).ToArray())
                : null;
        }

        internal bool HasOutlines => _outlineProgram.Value != null;

        internal PdfColorGlyphArt GetOutlineArt(int glyphId) => ReadOutlineArt(glyphId, thin: false);

        /// <summary>The outline without the points that change it by less than a five-hundredth of the font size.</summary>
        internal PdfColorGlyphArt GetThinOutlineArt(int glyphId) {
            lock (_outlines) {
                if (_outlines.TryGetValue(glyphId, out PdfColorGlyphArt? cached)) return cached;
            }
            PdfColorGlyphArt art = ReadOutlineArt(glyphId, thin: true);
            lock (_outlines) {
                if (_outlines.Count >= MaximumCachedColorGlyphs) _outlines.Clear();
                _outlines[glyphId] = art;
            }
            return art;
        }

        private PdfColorGlyphArt ReadOutlineArt(int glyphId, bool thin) {
            OfficeTrueTypeFont program = _outlineProgram.Value!;
            string path = program.TryGetGlyphOutline(glyphId, MaximumColorGlyphPoints, default, out List<List<OfficePoint>> contours)
                ? PdfColorGlyphArt.ToPathOperators(thin ? contours.ConvertAll(contour => PdfColorGlyphArt.Thin(contour, program.UnitsPerEm / 500D)) : contours) : string.Empty;
            return new PdfColorGlyphArt(program.UnitsPerEm, new[] { new PdfColorGlyphLayer(path, OfficeColor.Black, foreground: true) },
                isPlainOutline: true);
        }

        private static bool HasAnyTable(byte[] data, params string[] tags) {
            if (data.Length < 12) return false;
            int count = data[4] << 8 | data[5];
            for (int index = 0; index < count && 12 + index * 16 + 4 <= data.Length; index++) {
                if (Array.IndexOf(tags, System.Text.Encoding.ASCII.GetString(data, 12 + index * 16, 4)) >= 0) return true;
            }
            return false;
        }
    }

    /// <summary>Whether the font has color glyphs that can be painted, so its runs need glyph positions for their artwork.</summary>
    internal bool HasPaintedColorArt => _colorGlyphSource.Value.HasPaintedArt;

    /// <summary>
    /// Attaches the painted artwork of every glyph when the run shows a color glyph. PDF text
    /// embeds outlines only, so the writer paints this artwork over the invisible, extractable text.
    /// </summary>
    private PdfTextShowCommand WithColorGlyphArt(PdfTextShowCommand command, PdfGlyphRun run, string? palette = null) {
        ColorGlyphSource source = _colorGlyphSource.Value;
        if (!source.HasPaintedArt || run.Glyphs.Count == 0) return command;
        var art = new PdfColorGlyphArt?[run.Glyphs.Count];
        bool color = false;
        for (int index = 0; index < art.Length; index++) {
            art[index] = source.GetColorArt(run.Glyphs[index].GlyphId, palette);
            color |= art[index] != null;
        }
        if (!color) return command;
        for (int index = 0; index < art.Length; index++) {
            art[index] ??= source.GetOutlineArt(run.Glyphs[index].GlyphId);
        }
        return command.WithColorArt(art);
    }

    /// <summary>Attaches the plain outline of every glyph, for painting the text as shapes. Null when the font has no readable outlines.</summary>
    internal PdfTextShowCommand? WithGlyphOutlines(PdfTextShowCommand command) {
        ColorGlyphSource source = _colorGlyphSource.Value;
        return command.VisualGlyphs is { } glyphs && source.HasOutlines
            ? command.WithColorArt(glyphs.Select(glyph => source.GetThinOutlineArt(glyph.GlyphId)).ToArray()) : null;
    }

    /// <summary>The plain outline of one glyph.</summary>
    internal PdfColorGlyphArt GetGlyphOutline(int glyphId) => _colorGlyphSource.Value.GetThinOutlineArt(glyphId);

    /// <summary>
    /// Whether a painted glyph has no artwork the writer can draw, such as one with unreadable color data.
    /// PDF text paints outlines only, so such a glyph would leave a silent blank. The blank glyphs of
    /// whitespace and nonpainting controls are intentional and excluded.
    /// </summary>
    internal bool IsUnpaintableColorGlyph(int glyphId) {
        ColorGlyphSource source = _colorGlyphSource.Value;
        return source.Program != null && !source.BlankGlyphs!.Contains(glyphId) && source.Program.IsUnpaintableColorGlyph(glyphId);
    }

    /// <summary>Whether the font has color artwork that the preflight must inspect glyph by glyph.</summary>
    internal bool HasBitmapColorGlyphs {
        get {
            OfficeTrueTypeFont? program = _colorGlyphSource.Value.Program;
            return program?.HasUnreadColorTable == true;
        }
    }
}
