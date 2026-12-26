using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    // Below this size a clip of its own for every shape costs little and keeps the shapes independent.
    private const int MinimumSharedClipCommands = 1024;

    /// <summary>
    /// Paints the following shapes that share one complex clip path as a group clipped once. An illustration can clip
    /// thousands of shapes to a traced outline, and a copy of that outline for each of them would dominate the page.
    /// Returns the number of elements painted.
    /// </summary>
    private static int PaintSharedClip(OfficeDrawing drawing, List<PdfPageDrawingElement> elements, int start,
        Action<OfficeDrawing, PdfPageDrawingElement> paint, CancellationToken cancellationToken) {
        // A knockout group composites every element on its own.
        if (drawing.KnocksOutEarlierElements || !TryGetComplexClip(elements[start], out PdfPageClipPath clip)) return 0;
        int end = start + 1;
        while (end < elements.Count && TryGetComplexClip(elements[end], out PdfPageClipPath next) && next.Equals(clip)) end++;
        if (end - start < 2) return 0;
        if (clip.Width <= 0D || clip.Height <= 0D || !TryFitClipToDrawing(clip, drawing.Width, drawing.Height, out PdfPageClipPath fitted)) return end - start;
        if (!(fitted.Width > 0D) || !(fitted.Height > 0D) || fitted.ToOfficeClipPath(fitted.X, fitted.Y) is not OfficeClipPath clipPath) return 0;

        var shapes = new OfficeDrawing(drawing.Width, drawing.Height);
        for (int index = start; index < end; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfPageDrawingElement element = elements[index];
            paint(shapes, PdfPageDrawingElement.FromPrimitive(element.Primitive with { ClipPath = null }, element.Sequence).WithEffect(element.Effect));
        }
        if (shapes.Elements.Count == 0) return end - start;
        var clipped = new OfficeDrawing(fitted.Width, fitted.Height);
        clipped.AddDrawingForClippedRendering(shapes, -fitted.X, -fitted.Y, null);
        drawing.AddClippedDrawing(clipped, fitted.X, fitted.Y, clipPath);
        return end - start;
    }

    private static bool TryGetComplexClip(PdfPageDrawingElement element, out PdfPageClipPath clip) {
        clip = default;
        if (element.Kind != PdfPageDrawingElementKind.Primitive || !element.Effect.IsDefault ||
            element.TextClip != null || element.Primitive.FunctionPaint != null || element.Primitive.CompoundStroke != null ||
            element.Primitive.FillTilingPattern != null || element.Primitive.StrokeTilingPattern != null || element.Primitive.ClipPath is not { } own ||
            own.Commands.Count < MinimumSharedClipCommands) return false;
        clip = own;
        return true;
    }
}
