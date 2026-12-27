using OfficeIMO.Drawing;

namespace OfficeIMO;

internal static class OdfDrawnContent {
    /// <summary>Lists drawn elements of one kind, also inside the groups that hold content reaching over the edges of its shape.</summary>
    internal static IEnumerable<T> Drawn<T>(this OfficeDrawing drawing) where T : OfficeDrawingElement => drawing.Elements.SelectMany(static element =>
        element is OfficeDrawingEffectGroup group ? group.Drawing.Drawn<T>() : element is T match ? new[] { match } : Enumerable.Empty<T>());
}
