using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    /// <summary>
    /// Draws the glyphs of a run as drawings of their own. This covers descriptions that cannot be merged into the page's
    /// paint, such as glyphs made of text in another font or of strokes with joins.
    /// </summary>
    private bool TryRenderType3GlyphDrawings(
        PdfPageType3TextInvocation invocation,
        double pageWidth,
        double pageHeight,
        double paintOrderScale,
        Type3GlyphBudget type3GlyphBudget,
        TilingPatternResourceCache? tilingPatternResourceCache,
        TextContentParser.TextOutputBudget? textOutputBudget,
        PageContentBudget pageContentBudget,
        int contentNestingDepth,
        Action<OfficeDrawing, OfficeTransform, double, PdfContentOrderKey?, PdfPageDrawingEffect>? groupVisitor,
        PdfContentOrderKey? contentOrderPrefix) {
        // A glyph that shows text in its own font would never end.
        if (groupVisitor == null || pageContentBudget.DrawsType3Glyph) return false;
        foreach (PdfPageType3GlyphInvocation glyph in invocation.Glyphs) {
            if (glyph.Font.Type3 == null || glyph.FillPattern.HasValue || glyph.StrokePattern.HasValue) return false;
        }

        var groups = new List<(OfficeDrawing Drawing, OfficeTransform Transform)>();
        // Text repeats its letters across the runs of a page, and every one of them draws the same.
        var glyphs = pageContentBudget.Type3GlyphDrawings;
        int failureVersion = type3GlyphBudget.FailureVersion;
        pageContentBudget.DrawsType3Glyph = true;
        try {
            foreach (PdfPageType3GlyphInvocation glyph in invocation.Glyphs) {
                PdfType3FontResource type3 = glyph.Font.Type3!;
                PdfStream stream = type3.GetGlyph(glyph.CharacterCode);
                Matrix2D transform = Matrix2D.Multiply(glyph.Transform, type3.FontMatrix);
                // The drawing has the size it takes on the page, so its text and curves keep their detail.
                double scale = Math.Sqrt(Math.Abs(transform.A * transform.D - transform.B * transform.C));
                if (!(scale > 0D) || double.IsInfinity(scale)) continue;
                var key = (stream, type3.Resources, type3.FontBox, (glyph.FillColor, glyph.StrokeColor, glyph.FillOpacity, glyph.StrokeOpacity, glyph.RenderingIntent),
                    (glyph.StrokeWidth, glyph.StrokeDashStyle, glyph.StrokeDashPattern, glyph.StrokeLineCap, glyph.StrokeLineJoin), scale, contentNestingDepth,
                    pageContentBudget.CurrentShadingScale, pageContentBudget.SamplesPatternTile);
                if (!glyphs.TryGetValue(key, out var drawn)) {
                    drawn = CreateType3GlyphDrawing(stream, type3, glyph, scale, type3GlyphBudget, tilingPatternResourceCache,
                        textOutputBudget, pageContentBudget, contentNestingDepth, out bool supported);
                    if (!supported || type3GlyphBudget.FailureVersion != failureVersion) return false;
                    glyphs.Add(key, drawn);
                }
                if (drawn is not { } value) continue;
                (OfficeDrawing drawing, (double X1, double Y1, double X2, double Y2) box) = value;
                (double x, double y) = transform.Transform(box.X1, box.Y2);
                var placement = new OfficeTransform(transform.A / scale, -transform.B / scale, -transform.C / scale, transform.D / scale, x, pageHeight - y);
                if (glyph.ClipPath is not PdfPageClipPath clip) {
                    groups.Add((drawing, placement));
                    continue;
                }
                if (clip.Width <= 0D || clip.Height <= 0D || !TryFitClipToDrawing(clip, pageWidth, pageHeight, out clip)) continue;
                if (clip.ToOfficeClipPath(clip.X, clip.Y) is not OfficeClipPath clipPath) return false;
                var host = new OfficeDrawing(Math.Max(0.01D, clipPath.Width), Math.Max(0.01D, clipPath.Height));
                host.AddEffectDrawing(drawing, placement.Then(OfficeTransform.Translate(-clip.X, -clip.Y)));
                var clipped = new OfficeDrawing(pageWidth, pageHeight);
                clipped.AddClippedDrawing(host, clip.X, clip.Y, clipPath);
                groups.Add((clipped, OfficeTransform.Identity));
            }
        } catch (Exception exception) when (IsRecoverableType3ProjectionFailure(exception)) {
            return false;
        } finally {
            pageContentBudget.DrawsType3Glyph = false;
        }

        double step = Math.Abs(paintOrderScale) * 0.5D / (groups.Count + 1);
        for (int index = 0; index < groups.Count; index++) {
            groupVisitor(groups[index].Drawing, groups[index].Transform, invocation.PaintOrder + step * index,
                (contentOrderPrefix ?? PdfContentOrderKey.Root).Append(index), PdfPageDrawingEffect.Default);
        }
        return true;
    }

    // Returns null for a glyph that paints nothing.
    private (OfficeDrawing Drawing, (double X1, double Y1, double X2, double Y2) Box)? CreateType3GlyphDrawing(
        PdfStream stream,
        PdfType3FontResource type3,
        PdfPageType3GlyphInvocation glyph,
        double scale,
        Type3GlyphBudget type3GlyphBudget,
        TilingPatternResourceCache? tilingPatternResourceCache,
        TextContentParser.TextOutputBudget? textOutputBudget,
        PageContentBudget pageContentBudget,
        int contentNestingDepth,
        out bool supported) {
        supported = false;
        byte[] content = pageContentBudget.Decode(stream);
        double[]? metrics = null;
        bool isShape = false, paints = false;
        PdfContentStreamInterpreter.InterpretUntil(PdfContentSource.FromBytes(content), _limits.MaxContentOperations, operation => {
            if (operation.Name is not ("d0" or "d1")) return !(paints = true);
            isShape = operation.Name == "d1";
            metrics = operation.Operands.OfType<double>().ToArray();
            return true;
        }, maxNestingDepth: _limits.MaxContentNestingDepth, maxOperands: _limits.MaxContentOperands, maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth);
        if (!paints) {
            supported = true;
            return null;
        }

        (double X1, double Y1, double X2, double Y2) box = isShape && metrics is { Length: 6 }
            ? (Math.Min(metrics[2], metrics[4]), Math.Min(metrics[3], metrics[5]), Math.Max(metrics[2], metrics[4]), Math.Max(metrics[3], metrics[5]))
            : type3.FontBox;
        if (!(box.X2 > box.X1) || !(box.Y2 > box.Y1)) box = type3.FontBox;
        double width = (box.X2 - box.X1) * scale, height = (box.Y2 - box.Y1) * scale;
        if (!(width > 0D) || !(height > 0D) || width > MaximumType3GlyphDrawingSide || height > MaximumType3GlyphDrawingSide) return null;

        var dictionary = new PdfDictionary();
        dictionary.Items["Resources"] = type3.Resources;
        OfficeDrawing drawing = CreatePatternTileDrawing(
            new PdfStream(dictionary, content),
            type3.Resources,
            box,
            width,
            height,
            textOutputBudget ?? CreateTextOutputBudget(),
            pageContentBudget,
            type3GlyphBudget,
            tilingPatternResourceCache ?? new TilingPatternResourceCache(),
            requireSupportedType3Content: false,
            rejectImageContent: false,
            allowNestedPatterns: true,
            rejectColorOperators: false,
            contentNestingDepth + 1,
            invocationTextClippingBudget: null,
            patternTextClippingBudget: null,
            glyph.RenderingIntent,
            out _,
            out _,
            contentScale: scale,
            inheritedPaint: glyph);
        if (isShape) drawing.ApplyColorTint(glyph.FillColor);
        supported = true;
        return (drawing, box);
    }

    private const double MaximumType3GlyphDrawingSide = 20_000D;

    internal sealed partial class PageContentBudget {
        /// <summary>True while the description of a Type 3 glyph is drawn on its own.</summary>
        internal bool DrawsType3Glyph { get; set; }

        /// <summary>The glyphs already drawn on their own, by everything their drawing depends on. Null paints nothing.</summary>
        internal Dictionary<(PdfStream Stream, PdfDictionary Resources, (double X1, double Y1, double X2, double Y2) FontBox,
            (OfficeColor Fill, OfficeColor Stroke, double? FillOpacity, double? StrokeOpacity, OfficeIccRenderingIntent Intent) Paint,
            (double Width, OfficeStrokeDashStyle? DashStyle, PdfStrokeDashPattern? Dash, OfficeStrokeLineCap? Cap, OfficeStrokeLineJoin? Join) Pen,
            double Scale, int Depth, double ShadingScale, bool SamplesPatternTile),
            (OfficeDrawing Drawing, (double X1, double Y1, double X2, double Y2) Box)?> Type3GlyphDrawings { get; } = new();
    }
}
