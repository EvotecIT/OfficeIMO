using OfficeIMO.Drawing;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

public static partial class PdfPowerPointConverterExtensions {
    private const double KeptRegionScale = 3D;
    private const double MaximumKeptRegionPixels = 8_000_000D;

    /// <summary>Finds the part of the page that a kept region can paint, in page points.</summary>
    private static (double Left, double Top, double Right, double Bottom) MeasureKept(KeptRegion region, double pageWidth, double pageHeight, CancellationToken cancellationToken) {
        (double Left, double Top, double Right, double Bottom) all = (double.PositiveInfinity, double.PositiveInfinity, double.NegativeInfinity, double.NegativeInfinity);
        foreach (OfficeDrawingElement element in region.Elements) {
            var paint = (element is OfficeDrawingText text ? MeasureLetters(text) : OfficeDrawingRasterRenderer.MeasurePaint(element, cancellationToken)) ?? (0D, 0D, region.Canvas.Width, region.Canvas.Height);
            if (paint.Right <= paint.Left || paint.Bottom <= paint.Top) continue;
            var bounds = region.ToPage.TransformRectangleBounds(paint.Left, paint.Top, paint.Right - paint.Left, paint.Bottom - paint.Top);
            all = (Math.Min(all.Left, bounds.Left), Math.Min(all.Top, bounds.Top), Math.Max(all.Right, bounds.Right), Math.Max(all.Bottom, bounds.Bottom));
        }
        return (Math.Max(0D, Math.Max(all.Left, region.Window.Left)), Math.Max(0D, Math.Max(all.Top, region.Window.Top)),
            Math.Min(pageWidth, Math.Min(all.Right, region.Window.Right)), Math.Min(pageHeight, Math.Min(all.Bottom, region.Window.Bottom)));
    }

    // Letters can reach a little out of the place that the page has for them.
    private static (double Left, double Top, double Right, double Bottom)? MeasureLetters(OfficeDrawingText text) {
        // The outline keeps its width when the letters are slanted, and its corners can reach out further.
        double outline = text.OutlineStrokeColor.HasValue
            ? text.OutlineStrokeWidth * (text.OutlineStrokeLineJoin == OfficeStrokeLineJoin.Miter ? Math.Max(1D, text.OutlineStrokeMiterLimit * 0.5D) : 1D) : 0D;
        double margin = text.Font.Size + (text.RotationDegrees == 0D ? 0D : text.Width + text.Height);
        if (text.GlyphTransform is not { } transform) return (text.X - margin - outline, text.Y - margin - outline, text.X + text.Width + margin + outline, text.Y + text.Height + margin + outline);
        // Slanted letters are painted where the transform moves that place.
        var moved = transform.TransformRectangleBounds(text.X - margin, text.Y - margin, text.Width + 2D * margin, text.Height + 2D * margin);
        return (moved.Left - outline, moved.Top - outline, moved.Right + outline, moved.Bottom + outline);
    }

    /// <summary>Paints a kept region and adds it as one picture. It holds only pixels that the page shows.</summary>
    private static bool? WriteKeptRegion(PptCore.PowerPointSlide slide, KeptRegion region, EditablePagePlacement placement,
        double pageWidth, double pageHeight, CancellationToken cancellationToken) {
        var bounds = MeasureKept(region, pageWidth, pageHeight, cancellationToken);
        double width = bounds.Right - bounds.Left, height = bounds.Bottom - bounds.Top;
        if (width <= 0D || height <= 0D) return null;
        double scale = Math.Min(KeptRegionScale, Math.Sqrt(MaximumKeptRegionPixels / Math.Max(1D, width * height)));
        try {
            var canvas = new OfficeDrawing(pageWidth, pageHeight) { TextShapingProvider = region.Canvas.TextShapingProvider, TextShapingLanguage = region.Canvas.TextShapingLanguage };
            if (region.Page != null) canvas.Fonts.AddRange(region.Page.Fonts);
            if (region.Elements.TrueForAll(static element => element is OfficeDrawingText)) {
                // All letters of a word share one layer.
                canvas.AddEffectDrawing(region.Canvas.CreateElementsWithoutText(region.Elements, region.KeepsText), region.ToPage, 1D);
            } else foreach (OfficeDrawingElement element in region.Elements) {
                canvas.AddEffectDrawing(region.Canvas.CreateElementWithoutText(element, region.KeepsText), region.ToPage, 1D);
            }
            int left = (int)Math.Floor(bounds.Left * scale), top = (int)Math.Floor(bounds.Top * scale);
            int right = (int)Math.Min(Math.Ceiling(pageWidth * scale), Math.Ceiling(bounds.Right * scale));
            int bottom = (int)Math.Min(Math.Ceiling(pageHeight * scale), Math.Ceiling(bounds.Bottom * scale));
            OfficeRasterImage raster = OfficeDrawingRasterRenderer.RenderRegion(canvas, new OfficeDrawingRasterRenderOptions {
                Scale = scale, Background = OfficeColor.Transparent, PdfRasterConventions = true, CancellationToken = cancellationToken
            }, left, top, Math.Max(1, right - left), Math.Max(1, bottom - top));
            ApplyBlendAsOpacity(raster.PixelBuffer, region.BlendMode);
            if (!TryFindInk(raster, out int inkLeft, out int inkTop, out int inkWidth, out int inkHeight)) return null;
            if (inkWidth < raster.Width || inkHeight < raster.Height) {
                raster = OfficeRasterTransforms.Crop(raster, inkLeft, inkTop, inkWidth, inkHeight, cancellationToken);
            }
            EditableBounds target = placement.Map((left + inkLeft) / scale, (top + inkTop) / scale, inkWidth / scale, inkHeight / scale);
            AddPicture(slide, OfficePngWriter.Encode(raster, cancellationToken: cancellationToken), target);
            return true;
        } catch (Exception exception) when (exception is not OperationCanceledException and not OutOfMemoryException) {
            // One drawing that cannot be painted is reported as left out instead of ending the conversion.
            return false;
        }
    }

    /// <summary>
    /// A slide has no blend modes. Multiplying leaves what lies below white paint as it is and screening what lies below
    /// black paint, so that part of the paint becomes transparent instead of hiding the page.
    /// </summary>
    private static void ApplyBlendAsOpacity(byte[] pixels, OfficeBlendMode mode) {
        bool darkens = mode is OfficeBlendMode.Multiply or OfficeBlendMode.Darken or OfficeBlendMode.ColorBurn;
        if (!darkens && mode is not (OfficeBlendMode.Screen or OfficeBlendMode.Lighten or OfficeBlendMode.ColorDodge)) return;
        for (int index = 0; index < pixels.Length; index += 4) {
            int red = pixels[index], green = pixels[index + 1], blue = pixels[index + 2];
            int strength = darkens ? 255 - Math.Min(red, Math.Min(green, blue)) : Math.Max(red, Math.Max(green, blue));
            if (strength > 0) {
                for (int channel = index; channel < index + 3; channel++) {
                    pixels[channel] = (byte)(darkens ? 255 - (255 - pixels[channel]) * 255 / strength : pixels[channel] * 255 / strength);
                }
            }
            pixels[index + 3] = (byte)(pixels[index + 3] * strength / 255);
        }
    }

    private static bool TryFindInk(OfficeRasterImage image, out int left, out int top, out int width, out int height) {
        byte[] pixels = image.PixelBuffer;
        int right = -1, bottom = -1;
        left = image.Width;
        top = image.Height;
        for (int y = 0; y < image.Height; y++) {
            int row = y * image.Width * 4;
            for (int x = 0; x < image.Width; x++) {
                if (pixels[row + x * 4 + 3] == 0) continue;
                if (x < left) left = x;
                if (x > right) right = x;
                if (y < top) top = y;
                bottom = y;
            }
        }
        width = right - left + 1;
        height = bottom - top + 1;
        return right >= 0;
    }

    private static PptCore.PowerPointImage AddPicture(PptCore.PowerPointSlide slide, byte[] bytes, EditableBounds bounds) {
        using var stream = new MemoryStream(bytes, writable: false);
        OfficeLength left = OfficeLength.Points(bounds.Left), top = OfficeLength.Points(bounds.Top);
        OfficeLength width = OfficeLength.Points(bounds.Width), height = OfficeLength.Points(bounds.Height);
        PptCore.PowerPointImage picture = slide.AddImage(stream, left, top, width, height);
        // Preserve the PDF frame independently of the image's intrinsic pixel ratio.
        picture.Resize(width, height);
        picture.Position(left, top);
        return picture;
    }
}
