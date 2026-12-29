using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static readonly global::OfficeIMO.OfficeColor RunShadowColor = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.7D, 0.7D, 0.7D);

    /// <summary>A frame around the text of neighbouring runs on one line.</summary>
    private readonly record struct RunBorderBox(int Line, double Left, double Bottom, double Right, double Top, PdfRunEffects Effects);

    private static void AddRunBorder(ref List<RunBorderBox>? boxes, int line, double x, double y, double width, double height, PdfRunEffects effects) {
        if (width <= 0.001D || height <= 0.001D) return;
        boxes ??= new List<RunBorderBox>();
        // Bidirectional text can append to either side of the previous box.
        if (boxes.Count > 0 && boxes[boxes.Count - 1] is var previous && previous.Line == line && previous.Effects.HasSameBorder(effects) &&
            x <= previous.Right + 0.25D && x + width >= previous.Left - 0.25D) {
            boxes[boxes.Count - 1] = new RunBorderBox(line, Math.Min(previous.Left, x), Math.Min(previous.Bottom, y),
                Math.Max(previous.Right, x + width), Math.Max(previous.Top, y + height), effects);
            return;
        }
        boxes.Add(new RunBorderBox(line, x, y, x + width, y + height, effects));
    }

    /// <summary>Whether the space before a segment lies inside its frame. Before the first word of a run it belongs to the run before.</summary>
    private static bool FramesLeadingGap(List<RichSeg> line, int index) {
        RichSeg segment = line[index];
        return !segment.StartsRun || segment.Text.Length == 0 ||
            index > 0 && line[index - 1].Effects is { } previous && segment.Effects is { } effects && previous.HasSameBorder(effects);
    }

    private static void DrawRunBorders(StringBuilder sb, List<RunBorderBox> boxes, PdfCreateOptions options) {
        foreach (RunBorderBox box in boxes) {
            PdfPanelBorder side = box.Effects.CreateBorder();
            var style = new PdfPanelStyle { BorderColor = null, BorderWidth = global::OfficeIMO.OfficeLength.Zero,
                TopBorder = side, RightBorder = side, BottomBorder = side, LeftBorder = side };
            DrawPanelBorder(sb, style, box.Left, box.Bottom, box.Right - box.Left, box.Top - box.Bottom, grid: PaintGrid.For(options));
        }
    }

    /// <summary>
    /// Paints a soft shadow behind a run as shapes, so that searching and copying find the text once. Faint copies of the
    /// glyphs around the place of the shadow add up to its strength and blur its edge. Glyphs that the device grid moved cast
    /// their shadow from where they are painted.
    /// </summary>
    private static void AppendRunSoftShadow(StringBuilder sb, RichSeg segment, PdfRunSoftShadow shadow, PdfTextShowCommand command, PdfCreateOptions options,
        string fontResource, double fontSize, bool syntheticOblique, bool syntheticBold, double textRise, double x, double y,
        List<(PdfGlyphInfo Glyph, double X, double FontSize)> gridGlyphs) {
        PdfTrueTypeFontProgram? program = null;
        if (segment.NamedFont is { } named) options.TryGetNamedFontProgram(named, out program);
        else options.TryGetEmbeddedStandardFontProgram(segment.Font, out program);
        if (shadow.Color.A == 0 || program?.WithGlyphOutlines(command) is not { } outlines) return;
        double strength = shadow.Color.A / 255D;
        OfficeColor color = shadow.Color;
        // The edge falls off like a bell curve of this width, measured from the shadows Word paints.
        double softness = shadow.Blur / 3D;
        OfficePoint[] copies;
        if (options.WritesOpaqueArtwork) {
            // Without transparency the shadow is one copy in the color it has on the page.
            color = CompositeOverBackground(color, strength, options.PdfXTransparencyBackground);
            copies = new[] { new OfficePoint(shadow.OffsetX, -shadow.OffsetY) };
        } else if (softness < 0.05D) {
            copies = new[] { new OfficePoint(shadow.OffsetX, -shadow.OffsetY) };
        } else {
            copies = softness < 0.6D ? RunShadowCopies(shadow, (0D, 1), (softness * 1.5D, 8))
                : RunShadowCopies(shadow, (0D, 1), (softness * 0.84D, 6), (softness * 1.68D, 12));
            // Copies of this strength, one over the other, reach the strength of the whole. A full one would hardly fade at its
            // edge, where half of the copies meet.
            double share = 1D - Math.Pow(1D - Math.Min(0.9D, strength), 1D / copies.Length);
            const double faintest = 1D / 255D;
            if (share < faintest) {
                // Every copy would be stronger than its share, so fewer of them make up a very faint shadow.
                OfficePoint[] all = copies;
                int count = Math.Max(1, (int)Math.Round(Math.Log(1D - strength) / Math.Log(1D - faintest)));
                copies = Enumerable.Range(0, Math.Min(count, all.Length)).Select(index => all[index * all.Length / count]).ToArray();
                share = faintest;
            }
            color = OfficeColor.FromRgba(color.R, color.G, color.B, (byte)Math.Max(1D, Math.Round(share * 255D)));
        }
        var content = new ContentStreamBuilder(sb) { GlyphArtCopies = copies }.BeginText();
        content.TextMatrix(x, y).Font(fontResource, fontSize, syntheticOblique, syntheticBold: syntheticBold).FillColor(color);
        ApplyRichTextSpacing(content, segment.HorizontalTextScaling, segment.CharacterSpacing, 0D);
        if (gridGlyphs.Count == command.GlyphCount)
            content.PaintGlyphOutlines(gridGlyphs.Select(glyph => (program.GetGlyphOutline(glyph.Glyph.GlyphId), glyph.X, glyph.FontSize)), textRise);
        else content.PaintGlyphOutlines(outlines, fontSize, textRise);
        // Spacing is graphics state, which outlasts the text object and would reach the text painted next.
        ResetRichTextSpacing(content, segment.HorizontalTextScaling, segment.CharacterSpacing, 0D);
        content.EndText();
    }

    private static OfficePoint[] RunShadowCopies(PdfRunSoftShadow shadow, params (double Radius, int Count)[] rings) =>
        rings.SelectMany(ring => Enumerable.Range(0, ring.Count).Select(index => {
            double angle = (index + 0.25D) * 2D * Math.PI / ring.Count;
            return new OfficePoint(shadow.OffsetX + ring.Radius * Math.Cos(angle), -shadow.OffsetY + ring.Radius * Math.Sin(angle));
        })).ToArray();

    /// <summary>Paints the gray copy that lies behind a shadowed run. It repeats the run's glyphs, so readers must skip it.</summary>
    private static void AppendRunShadow(StringBuilder sb, RichSeg segment, PdfTextShowCommand command, string fontResource, double fontSize,
        bool syntheticOblique, bool syntheticBold, double textRise, double x, double y) {
        double offset = fontSize * 0.045D;
        var content = new ContentStreamBuilder(sb).BeginText();
        content.TextMatrix(x + offset, y - offset).Font(fontResource, fontSize, syntheticOblique, syntheticBold: syntheticBold).FillColor(RunShadowColor);
        if (Math.Abs(textRise) > 0.0001D) content.TextRise(textRise);
        ApplyRichTextSpacing(content, segment.HorizontalTextScaling, segment.CharacterSpacing, 0D);
        content.ShowText(command, fontSize, textRise, true);
        ResetRichTextSpacing(content, segment.HorizontalTextScaling, segment.CharacterSpacing, 0D);
        if (Math.Abs(textRise) > 0.0001D) content.TextRise(0D);
        content.EndText();
    }
}
