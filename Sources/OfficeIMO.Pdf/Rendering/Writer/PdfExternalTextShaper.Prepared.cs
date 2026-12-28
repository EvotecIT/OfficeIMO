using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfExternalTextShaper {
    // Glyph ids are meaningful only within the exact static TrueType program selected by PDF.
    internal static bool MatchesPreparedFont(OfficePreparedTextShaping prepared, PdfTrueTypeFontProgram font) =>
        prepared.Program is OfficeTrueTypeFont source && source.CollectionIndex == null
        && source.UnitsPerEm == font.UnitsPerEm
        && HasSameBytes(source.FontDataForShaping, font.FontDataForInspection);

    // Every placed letter asks, so whole fonts are compared once and the last answer is kept for each.
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<byte[], FontComparison> FontComparisons = new();

    private sealed class FontComparison {
        internal (WeakReference<byte[]> Font, bool Same)? Last;
    }

    private static bool HasSameBytes(byte[] source, byte[] font) {
        if (ReferenceEquals(source, font)) return true;
        FontComparison comparison = FontComparisons.GetOrCreateValue(source);
        lock (comparison) {
            if (comparison.Last is { } last && last.Font.TryGetTarget(out byte[]? known) && ReferenceEquals(known, font)) return last.Same;
            bool same = source.AsSpan().SequenceEqual(font);
            comparison.Last = (new WeakReference<byte[]>(font), same);
            return same;
        }
    }

    internal static PdfTextShowCommand BuildPreparedTextCommand(OfficePreparedTextShaping prepared,
        PdfTrueTypeFontProgram font, double size) {
        prepared.CancellationToken.ThrowIfCancellationRequested();
        if (!MatchesPreparedFont(prepared, font))
            throw new InvalidOperationException("Prepared drawing glyphs do not belong to the selected embedded PDF font.");
        return BuildGlyphRun(prepared.Text, prepared.Result, font.GlyphCount, font.UnitsPerEm,
            font.GetGlyphWidth1000, font.RecordGlyphUsage, includeActualText: false, recordClusterText: font.RecordClusterGlyphText)
            .ToTextShowCommand().AsPlacedText().SetFontUnitLayoutAdvance(prepared.Measure(size) * 1000D / size);
    }
}
