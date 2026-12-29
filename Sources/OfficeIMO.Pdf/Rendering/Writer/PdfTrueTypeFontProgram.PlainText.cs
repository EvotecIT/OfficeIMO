namespace OfficeIMO.Pdf;

internal sealed partial class PdfTrueTypeFontProgram {
    // Shared by every document fork, like the caches of shaped text.
    private readonly Lazy<PdfPlainText?> _plainText;
    private readonly Lazy<PdfPlainText?> _nominalPlainText;
    private PlainTextUsage? _plainTextUsage;

    /// <summary>The font's tables for printable ASCII in a shaping mode; null when such text always needs the general shaper.</summary>
    internal PdfPlainText? GetPlainText(PdfTextShapingMode mode) =>
        mode == PdfTextShapingMode.OpenTypeLigatures ? _plainText.Value : _nominalPlainText.Value;

    /// <summary>Measures text the tables can shape, in 1/1000 em, and records its glyphs as shaping does.</summary>
    internal bool TryMeasurePlainText(string text, PdfTextShapingMode mode, out int advance) {
        advance = 0;
        if (GetPlainText(mode) is not { } plain || !plain.TryMeasure(text, out advance)) return false;
        RecordPlainTextUsage(text, plain);
        return true;
    }

    /// <summary>
    /// Shapes text the tables can shape, with the effects <see cref="ShapeText(string, PdfTextShapingOptions)"/> has. The
    /// options must be the ones resolved for the text.
    /// </summary>
    internal bool TryShapePlainText(string text, in PdfTextShapingOptions options, out PdfGlyphRun run) {
        if (!PdfPlainText.Accepts(options) || _plainText.Value is not { } plain || !plain.TryShape(text, options.Direction, out run)) {
            run = null!;
            return false;
        }
        RecordPlainTextUsage(text, plain);
        options.ProviderShapedTextRecorder?.Invoke(text, FontName, false, true);
        return true;
    }

    /// <summary>
    /// Prepares text the tables can shape for writing glyph by glyph: records its glyphs and returns the code of each
    /// character. Returns false when a glyph needs ActualText, a grid position or artwork.
    /// </summary>
    internal bool TryGetPlainTextCodes(string text, PdfTextShapingMode mode, out PdfPlainText plain, out int[] codes) {
        plain = null!;
        codes = Array.Empty<int>();
        if (GetPlainText(mode) is not { } tables || _textPins.TextPlacement != null || HasPaintedColorArt || !tables.TryMeasure(text, out _)) return false;
        PlainTextUsage usage = RecordPlainTextUsage(text, tables);
        if (mode != PdfTextShapingMode.OpenTypeLigatures) {
            // Text written one glyph per character shows the glyphs themselves, never a substitute code.
            plain = tables;
            codes = tables.NominalGlyphs;
            return true;
        }
        foreach (char character in text) {
            ref int known = ref usage.Codes[character - ' '];
            int code = Volatile.Read(ref known);
            if (code == 0) {
                code = _textPins.TryResolveCode(tables.GetGlyph(character), PdfPlainText.GetCharacterText(character), out int resolved) ? resolved : -1;
                Volatile.Write(ref known, code);
            }
            if (code < 0) return false;
        }
        plain = tables;
        codes = usage.Codes;
        return true;
    }

    // Recording a character again changes nothing until the usage is reset, so the lock is entered once per character.
    private PlainTextUsage RecordPlainTextUsage(string text, PdfPlainText plain) {
        object generation = Volatile.Read(ref _usageGeneration);
        PlainTextUsage? usage = Volatile.Read(ref _plainTextUsage);
        if (usage == null || !ReferenceEquals(usage.Generation, generation)) {
            usage = new PlainTextUsage(generation);
            Volatile.Write(ref _plainTextUsage, usage);
        }
        foreach (char character in text) {
            ref bool recorded = ref usage.Recorded[character - ' '];
            if (Volatile.Read(ref recorded)) continue;
            lock (_usageLock) RecordNormalizedGlyphUsage(plain.GetGlyph(character), PdfPlainText.GetCharacterText(character));
            Volatile.Write(ref recorded, true);
        }
        return usage;
    }

    private sealed class PlainTextUsage {
        internal PlainTextUsage(object generation) => Generation = generation;
        internal object Generation { get; }
        internal bool[] Recorded { get; } = new bool[PdfPlainText.CharacterCount];
        /// <summary>The code that paints each character: zero until read, negative when ToUnicode cannot carry the character.</summary>
        internal int[] Codes { get; } = new int[PdfPlainText.CharacterCount];
    }
}
