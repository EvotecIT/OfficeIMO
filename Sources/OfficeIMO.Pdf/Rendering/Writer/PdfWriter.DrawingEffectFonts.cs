using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// The fonts a document writes its text in, for pictures and outlines of the same letters. Without them a drawing would take
    /// the installed fonts, which can differ from those of the document or be excluded by its settings.
    /// </summary>
    internal sealed class DrawingEffectFonts {
        private readonly PdfCreateOptions _options;
        private readonly OfficeFontFaceCollection _fonts = new();
        private readonly Dictionary<(string Family, OfficeFontStyle Style), byte[]?> _faces = new();
        private readonly Dictionary<(byte[] Data, OfficeFontStyle Style), bool> _fallbacks = new();

        internal DrawingEffectFonts(PdfCreateOptions options) => _options = options;

        /// <summary>Gives a drawing the fonts and shaping of the document. Returns false when a font of the text has no outlines to draw.</summary>
        internal bool TryApply(IEnumerable<OfficeRichTextRun> runs, OfficeDrawing drawing, CancellationToken cancellationToken) {
            foreach (OfficeRichTextRun run in runs)
                if (run.Text.Length > 0 && !TryInclude(run, cancellationToken)) return false;
            drawing.Fonts.AddRange(_fonts);
            drawing.TextShapingProvider = _options.TextShapingProvider;
            drawing.TextShapingLanguage = _options.EffectiveTextShapingLanguage;
            return true;
        }

        private bool TryInclude(OfficeRichTextRun run, CancellationToken cancellationToken) {
            string family = run.FontFamily ?? string.Empty;
            OfficeFontStyle style = run.FontStyle & (OfficeFontStyle.Bold | OfficeFontStyle.Italic);
            if (!_faces.TryGetValue((family, style), out byte[]? own)) {
                foreach (DrawingFontRun part in ResolveDrawingFonts(" ", run.FontSizePoints, run.FontFamily, style, null, _options, cancellationToken))
                    if (part.Data != null && _fonts.TryAdd(family, part.Data, Descriptor(part, style))) own = part.Data;
                _faces.Add((family, style), own);
            }
            if (own == null) return false;

            // Characters the font lacks come from the fallback fonts of the document.
            foreach (DrawingFontRun part in ResolveDrawingFonts(run.Text, run.FontSizePoints, run.FontFamily, style, null, _options, cancellationToken)) {
                if (part.Data == null) return false;
                if (ReferenceEquals(part.Data, own)) continue;
                if (!_fallbacks.TryGetValue((part.Data, style), out bool added)) {
                    string name = "PDF fallback " + part.Family + " " + part.Font;
                    added = _fonts.TryAdd(name, part.Data, Descriptor(part, style));
                    if (added) _fonts.AddFallbackFamily(name);
                    _fallbacks.Add((part.Data, style), added);
                }
                if (!added) return false;
            }
            return true;
        }

        // A face the document slants or thickens itself is registered as it is, so the drawing does the same.
        private static OfficeFontFaceDescriptor Descriptor(DrawingFontRun part, OfficeFontStyle style) =>
            OfficeFontFaceDescriptor.FromStyle(style & ~((part.SyntheticBold ? OfficeFontStyle.Bold : 0) | (part.SyntheticOblique ? OfficeFontStyle.Italic : 0)));
    }
}
