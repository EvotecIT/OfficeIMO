using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// The fonts a document writes its text in, for pictures and outlines of the same letters. Without them a drawing would take
    /// the installed fonts, which can differ from those of the document or be excluded by its settings.
    /// </summary>
    internal sealed class DrawingEffectFonts {
        private readonly PdfCreateOptions _options;
        // The faces are kept here, without an order among the fallback fonts, which each text brings itself.
        private readonly OfficeFontFaceCollection _fonts = new();
        private readonly Dictionary<(string Family, OfficeFontStyle Style), byte[]?> _faces = new();
        private readonly Dictionary<(byte[] Data, OfficeFontStyle Style), string?> _fallbacks = new();

        internal DrawingEffectFonts(PdfCreateOptions options) => _options = options;

        /// <summary>
        /// Gives a drawing the fonts and shaping of the document. Returns false when it cannot draw a part of the text in the
        /// font the document writes it in, because the font has no outlines, lacks a character or serves only some characters.
        /// </summary>
        internal bool TryApply(IEnumerable<OfficeRichTextRun> runs, OfficeDrawing drawing, CancellationToken cancellationToken) {
            var fallbacks = new List<string>();
            var parts = new List<(string Text, string Family, OfficeFontStyle Style, string? Font)>();
            foreach (OfficeRichTextRun run in runs)
                if (run.Text.Length > 0 && !TryInclude(run, fallbacks, parts, cancellationToken)) return false;
            drawing.Fonts.AddRange(_fonts);
            foreach (string fallback in fallbacks) drawing.Fonts.AddFallbackFamily(fallback);
            // A drawing takes an installed font for a character that its own fonts do not have.
            foreach ((string text, string family, OfficeFontStyle style, string? font) in parts)
                foreach (OfficeFontFallbackRun planned in drawing.Fonts.PlanFallbackRuns(text, family, style))
                    if (!drawing.Fonts.TryResolveFaceForText(planned.Text, planned.FamilyRequest, out OfficeFontFace? face, OfficeFontFaceDescriptor.FromStyle(style))
                        || font != null && !string.Equals(face!.FamilyName, font, StringComparison.OrdinalIgnoreCase)) return false;
            drawing.TextShapingProvider = _options.TextShapingProvider;
            drawing.TextShapingLanguage = _options.EffectiveTextShapingLanguage;
            return true;
        }

        private bool TryInclude(OfficeRichTextRun run, List<string> fallbacks, List<(string Text, string Family, OfficeFontStyle Style, string? Font)> parts, CancellationToken cancellationToken) {
            string family = run.FontFamily ?? string.Empty;
            OfficeFontStyle style = run.FontStyle & (OfficeFontStyle.Bold | OfficeFontStyle.Italic);
            if (!_faces.TryGetValue((family, style), out byte[]? own)) {
                foreach (DrawingFontRun part in ResolveDrawingFonts(" ", run.FontSizePoints, run.FontFamily, style, null, _options, cancellationToken))
                    if (part.Data != null && _fonts.TryAdd(family, part.Data, Descriptor(part, style))) own = part.Data;
                _faces.Add((family, style), own);
            }
            if (own == null) return false;

            // The document writes a replacement for a character that none of its fonts has, so the text itself is checked as well.
            parts.Add((run.Text, family, style, null));
            // Characters the font lacks come from the fallback fonts of the document.
            foreach (DrawingFontRun part in ResolveDrawingFonts(run.Text, run.FontSizePoints, run.FontFamily, style, null, _options, cancellationToken)) {
                if (part.Data == null) return false;
                string? font = family;
                if (!ReferenceEquals(part.Data, own)) {
                    if (!_fallbacks.TryGetValue((part.Data, style), out font)) {
                        font = "PDF fallback " + part.Family + " " + part.Font;
                        if (!_fonts.TryAdd(font, part.Data, Descriptor(part, style))) font = null;
                        _fallbacks.Add((part.Data, style), font);
                    }
                    if (font == null) return false;
                    if (!fallbacks.Contains(font)) fallbacks.Add(font);
                }
                if (part.Run.Text.Length > 0) parts.Add((part.Run.Text, family, style, font));
            }
            return true;
        }

        // A face the document slants or thickens itself is registered as it is, so the drawing does the same.
        private static OfficeFontFaceDescriptor Descriptor(DrawingFontRun part, OfficeFontStyle style) =>
            OfficeFontFaceDescriptor.FromStyle(style & ~((part.SyntheticBold ? OfficeFontStyle.Bold : 0) | (part.SyntheticOblique ? OfficeFontStyle.Italic : 0)));
    }
}
