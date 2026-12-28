namespace OfficeIMO.Pdf;

public sealed partial class PdfPageInteractionMap {
    // Text-markup annotations commonly cover an OCR text layer, so painted-invisible OCR text counts as covered text.
    private static readonly PdfPageInteractionOptions MarkupTextOptions = new PdfPageInteractionOptions { IncludeTextRenderingMode3 = true };

    /// <summary>Builds the text elements that the page's text-markup annotations cover, in extraction order.</summary>
    /// <remarks>Runs whose font encoding cannot be mapped to Unicode are left out rather than failing the page, so
    /// covered text degrades to the decodable runs, as inspection recovery does for the logical read.</remarks>
    internal static IReadOnlyList<PdfPageInteractionRegion> CreateMarkupTextRegions(
        PdfReadPage page, IReadOnlyList<PdfAnnotation> annotations, CancellationToken cancellationToken) {
        var quads = new List<PdfSelectionQuad>();
        foreach (PdfAnnotation annotation in annotations) {
            if (annotation.IsTextMarkup) quads.AddRange(GetMarkupQuads(page, annotation));
        }
        if (quads.Count == 0) return Array.Empty<PdfPageInteractionRegion>();
        (double Width, double Height) size = page.GetInteractionPageSize();
        IReadOnlyList<PdfTextSpan> spans = page.GetInteractionTextSpans(int.MaxValue, int.MaxValue, cancellationToken,
            onUnmappableText: static (_, _) => { });
        var regions = new List<PdfPageInteractionRegion>();
        AddTextRegions(page, size.Width, size.Height, MarkupTextOptions, regions, static _ => null, spans,
            glyph => IsCovered(glyph, quads), cancellationToken);
        return regions.AsReadOnly();
    }

    /// <summary>Joins the text elements whose centers lie inside the annotation's /QuadPoints, or inside /Rect when
    /// the annotation has no valid quad points, using the same separators as <see cref="GetSelectedText"/>.</summary>
    internal static string GetMarkupText(PdfReadPage page, IReadOnlyList<PdfPageInteractionRegion> textRegions, PdfAnnotation annotation,
        CancellationToken cancellationToken) {
        List<PdfSelectionQuad> quads = GetMarkupQuads(page, annotation);
        if (quads.Count == 0) return string.Empty;
        var selected = new List<PdfPageInteractionRegion>();
        for (int i = 0; i < textRegions.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (IsCovered(textRegions[i].Quad, quads)) selected.Add(textRegions[i]);
        }

        return JoinSelectedText(selected).Trim();
    }

    private static bool IsCovered(PdfSelectionQuad glyph, List<PdfSelectionQuad> quads) {
        double x = (glyph.TopLeft.X + glyph.TopRight.X + glyph.BottomRight.X + glyph.BottomLeft.X) / 4D;
        double y = (glyph.TopLeft.Y + glyph.TopRight.Y + glyph.BottomRight.Y + glyph.BottomLeft.Y) / 4D;
        for (int q = 0; q < quads.Count; q++) {
            if (quads[q].Contains(x, y)) return true;
        }
        return false;
    }

    private static List<PdfSelectionQuad> GetMarkupQuads(PdfReadPage page, PdfAnnotation annotation) {
        double pageHeight = page.GetInteractionPageSize().Height;
        IReadOnlyList<double> points = annotation.QuadPoints;
        var quads = new List<PdfSelectionQuad>(Math.Max(1, points.Count / 8));
        for (int offset = 0; offset + 8 <= points.Count; offset += 8) {
            var corners = new PdfSelectionPoint[4];
            bool finite = true;
            for (int corner = 0; corner < 4; corner++) {
                double x = points[offset + corner * 2];
                double y = points[offset + corner * 2 + 1];
                if (!IsFinite(x) || !IsFinite(y)) { finite = false; break; }
                corners[corner] = ToTopLeft(page.TransformPointToVisual(x, y), pageHeight);
            }
            // A degenerate group covers nothing; skipping it lets an annotation with only such groups fall back to /Rect.
            if (finite && PdfSelectionQuad.FromUnorderedCorners(corners) is { } quad) quads.Add(quad);
        }

        if (quads.Count == 0 && annotation.Width > 0D && annotation.Height > 0D &&
            IsFinite(annotation.X1) && IsFinite(annotation.Y1) && IsFinite(annotation.X2) && IsFinite(annotation.Y2)) {
            if (PdfSelectionQuad.FromUnorderedCorners(new[] {
                ToTopLeft(page.TransformPointToVisual(annotation.X1, annotation.Y2), pageHeight),
                ToTopLeft(page.TransformPointToVisual(annotation.X2, annotation.Y2), pageHeight),
                ToTopLeft(page.TransformPointToVisual(annotation.X2, annotation.Y1), pageHeight),
                ToTopLeft(page.TransformPointToVisual(annotation.X1, annotation.Y1), pageHeight)
            }) is { } rectangle) quads.Add(rectangle);
        }

        return quads;
    }
}
