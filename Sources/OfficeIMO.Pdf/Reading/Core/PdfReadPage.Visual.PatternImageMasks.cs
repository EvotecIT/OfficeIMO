using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    internal sealed partial class PageContentBudget {
        private TilingPatternResourceCache? _imageMaskPatterns;

        /// <summary>Whether image placements are read to be drawn, so image masks need the pattern they are painted with.</summary>
        internal bool ResolvesImageMaskPatterns { get; set; }

        private TilingPatternResourceCache ImageMaskPatterns =>
            _imageMaskPatterns ??= new TilingPatternResourceCache(CancellationToken);

        /// <summary>Completes the pattern selection of a painted image mask with the pattern itself.</summary>
        internal PdfPagePatternSelection? ResolveImageMaskPattern(PdfPagePatternSelection? selection, PdfDictionary? resources,
            PdfDictionary image, int contentNestingDepth) {
            if (!ResolvesImageMaskPatterns || selection is not { TilingPattern: null, ShadingPattern: null } fill || resources == null ||
                _page.ResolveObject(image.Items.TryGetValue("ImageMask", out PdfObject? mask) ? mask : null) is not PdfBoolean { Value: true }) return selection;
            var names = new HashSet<string>(StringComparer.Ordinal) { fill.Name };
            var intents = new HashSet<(string Name, OfficeIccRenderingIntent Intent)> { (fill.Name, fill.RenderingIntent) };
            string key = PdfRenderingIntentResolver.BuildResourceKey(fill.Name, fill.RenderingIntent);
            PdfPageShadingPatternResource? shading =
                _page.GetShadingPatternResources(resources, names, intents, pageContentBudget: this).TryGetValue(key, out var shadingPattern) &&
                (shadingPattern.IsSupported || shadingPattern.Shading.FunctionShading != null) ? shadingPattern : null;
            PdfPageTilingPatternResource? tiling = null;
            if (!shading.HasValue) {
                _page.GetTilingPatternResources(resources, names, ImageMaskPatterns, pageContentBudget: this,
                    contentNestingDepth: contentNestingDepth, allowNestedPatternContent: true,
                    invokedPatternIntents: intents, paintTransform: fill.PaintTransform).TryGetValue(key, out tiling);
            }
            return new PdfPagePatternSelection(fill.Name, fill.Tint, fill.BaseColorSpace, tiling, shading, fill.PaintTransform,
                fill.ComponentCount, fill.RenderingIntent);
        }
    }

    /// <summary>Paints the selected pattern over the image and keeps it where the mask marks the page.</summary>
    private static bool TryAddPatternImageMask(OfficeDrawing drawing, double pageHeight, PdfImagePlacement placement,
        PdfExtractedImage image, CancellationToken cancellationToken) {
        if (!image.IsImageMask || !image.IsImageFile || image.Width <= 0 || image.Height <= 0 ||
            placement.FillPattern is not PdfPagePatternSelection selection ||
            selection is { TilingPattern: null, ShadingPattern: null }) return false;
        OfficeTransform unitSquare = CreateImageUnitSquareTransform(placement, pageHeight);
        if (!unitSquare.TryInvert(out _)) return false;
        (double left, double top, double right, double bottom) = GetUnitSquareBounds(unitSquare);
        PdfPageClipPath area = PdfPageClipPath.Rectangle(left, top, right - left, bottom - top);
        if (placement.ClipPath.HasValue) area = PdfPageClipPath.ResolveActiveClip(area, placement.ClipPath.Value);
        if (!TryFitClipToDrawing(area, drawing.Width, drawing.Height, out PdfPageClipPath fitted)) return true;
        OfficeClipPath? clip = fitted.ToOfficeClipPath(fitted.X, fitted.Y);
        if (clip == null) return false;

        var pattern = new OfficeDrawing(fitted.Width, fitted.Height);
        if (!TryAddPatternRectangle(pattern, selection, fitted.X, fitted.Y, pageHeight, placement.PaintOrder)) return false;
        var mask = new OfficeDrawing(fitted.Width, fitted.Height);
        TryAddFullMatrixImage(mask, image, image.GetDrawingBytes(cancellationToken),
            unitSquare.Then(OfficeTransform.Translate(-fitted.X, -fitted.Y)), placement.AuthoredOpacity ?? 1D, clipPath: null);
        var masked = new OfficeDrawing(fitted.Width, fitted.Height);
        masked.AddEffectDrawing(pattern, OfficeTransform.Identity, OfficeBlendMode.Normal, new OfficeDrawingSoftMask(mask));
        drawing.AddClippedDrawing(masked, fitted.X, fitted.Y, clip);
        return true;
    }

    // Fills a drawing with the part of a page's pattern that starts at the given page position.
    private static bool TryAddPatternRectangle(OfficeDrawing drawing, PdfPagePatternSelection selection, double x, double y,
        double pageHeight, double paintOrder) {
        OfficeTransform toDrawing = OfficeTransform.Translate(-x, -y);
        PdfPageTilingPatternPaint? tiling = null;
        OfficeLinearGradient? linear = null;
        OfficeRadialGradient? radial = null;
        if (selection.ShadingPattern is PdfPageShadingPatternResource shading) {
            if (shading.Shading.FunctionShading is PdfFunctionShading field) {
                Matrix2D matrix = Matrix2D.Multiply(selection.PaintTransform, shading.Matrix);
                OfficeTransform fieldTransform = new OfficeTransform(matrix.A, matrix.B, matrix.C, matrix.D, matrix.E, matrix.F)
                    .Then(new OfficeTransform(1D, 0D, 0D, -1D, 0D, pageHeight)).Then(toDrawing);
                if (!fieldTransform.TryInvert(out _)) return false;
                AddFunctionShading(drawing, PdfPageVisualPrimitive.FunctionRectangle(0D, 0D, drawing.Width, drawing.Height,
                    new PdfPageFunctionPaint(field, fieldTransform), 1D, null, paintOrder), new PdfTextClippingBudget());
                return true;
            }
            PdfPageContentVisualParser.CreateShadingGradients(shading, x, y, drawing.Width, drawing.Height,
                selection.PaintTransform, pageHeight, out linear, out radial);
            if (linear == null && radial == null) return false;
        } else {
            if (selection.TilingPattern is not PdfPageTilingPatternResource resource) return false;
            tiling = CreateTilingPatternPaint(selection, resource, pageHeight, null);
            tiling = new PdfPageTilingPatternPaint(tiling.Resource, tiling.Transform.Then(toDrawing), tiling.Tint, tiling.Opacity);
        }
        PdfPageVisualPrimitive rectangle = PdfPageVisualPrimitive.Rectangle(0D, 0D, drawing.Width, drawing.Height, OfficeColor.Black,
            null, 0D, OfficeStrokeDashStyle.Solid, null, null, null, null, null, paintOrder)
            .WithPaints(OfficeColor.Black, tiling, linear, radial, OfficeColor.Black, null, null, null);
        AddVisualPrimitive(drawing, rectangle, new PdfTextClippingBudget(), allowRedundantPageClipRemoval: false);
        return true;
    }
}
