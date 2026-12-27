namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    /// <summary>
    /// Adds what the picture of a filter result cannot hold: the text of the element, once per run at the start of its
    /// baseline, and its links. Text inside patterns and masks is only paint, as in a browser.
    /// </summary>
    private static void AddFilteredSemantics(OfficeDrawing source, OfficeTransform placement, OfficeDrawing target) =>
        AddFilteredSemantics(source, placement, target, (0D, 0D, target.Width, target.Height));

    private static void AddFilteredSemantics(OfficeDrawing source, OfficeTransform placement, OfficeDrawing target,
        (double Left, double Top, double Right, double Bottom) visible, bool linksOnly = false) {
        foreach (OfficeDrawingElement element in source.Elements) {
            switch (element) {
                case OfficeDrawingText text:
                    AddText(text.Text, text.X, text.Y + text.Font.Size);
                    break;
                case OfficeDrawingRichText rich:
                    AddText(string.Concat(rich.Runs.Select(run => run.Text)), rich.X, rich.Y + rich.Height);
                    break;
                case OfficeDrawingGroup group: {
                    // The text of the group replaces that of its content, which can still hold links.
                    if (group.ActualText != null) AddText(group.ActualText, group.ActualTextAnchorX, group.ActualTextAnchorY);
                    OfficeTransform inner = OfficeTransform.Translate(group.X + group.ContentOffsetX, group.Y + group.ContentOffsetY);
                    OfficeTransform frame = OfficeTransform.Translate(group.X, group.Y);
                    if (group.FrameTransform.HasValue) {
                        OfficeTransform destination = group.FrameTransform.Value.CreateDestinationTransform();
                        inner = inner.Then(destination);
                        frame = frame.Then(destination);
                    }
                    // Filters leave the active area of a link as it is, clip shapes do not. A link stays a rectangle, so it is cut to the bounds of the shape.
                    var shape = ReadClipBounds(group.ClipPath);
                    if (!(shape.Right > shape.Left && shape.Bottom > shape.Top)) shape = default;
                    var clip = frame.Then(placement).TransformRectangleBounds(shape.Left, shape.Top, shape.Right - shape.Left, shape.Bottom - shape.Top);
                    AddFilteredSemantics(group.InnerDrawing, inner.Then(placement), target,
                        (Math.Max(visible.Left, clip.Left), Math.Max(visible.Top, clip.Top), Math.Min(visible.Right, clip.Right), Math.Min(visible.Bottom, clip.Bottom)),
                        linksOnly || group.ActualText != null);
                    break;
                }
                case OfficeDrawingEffectGroup effect:
                    AddFilteredSemantics(effect.InnerDrawing, effect.Transform.Then(placement), target, visible, linksOnly);
                    break;
                case OfficeDrawingLink link: {
                    var bounds = placement.TransformRectangleBounds(link.X, link.Y, link.Width, link.Height);
                    double left = Math.Max(visible.Left, bounds.Left), top = Math.Max(visible.Top, bounds.Top);
                    double right = Math.Min(visible.Right, bounds.Right), bottom = Math.Min(visible.Bottom, bounds.Bottom);
                    if (right > left && bottom > top) target.AddHyperlink(link.Uri, left, top, right - left, bottom - top, link.AltText, link.AltTextTitle);
                    break;
                }
            }
        }

        void AddText(string text, double x, double y) {
            if (linksOnly || string.IsNullOrWhiteSpace(text)) return;
            OfficePoint anchor = placement.TransformPoint(new OfficePoint(x, y));
            target.AddActualTextDrawing(text, new OfficeDrawing(target.Width, target.Height), anchor.X, anchor.Y);
        }
    }

    /// <summary>The area that a clip shape, and every shape it is combined with, can show.</summary>
    private static (double Left, double Top, double Right, double Bottom) ReadClipBounds(OfficeClipPath clip) {
        (double Left, double Top, double Right, double Bottom) bounds = clip.Commands.Count > 0
            ? OfficePathGeometry.Bounds(clip.Commands)
            : (0D, 0D, clip.Width, clip.Height);
        foreach (OfficeClipPath other in clip.Intersections) {
            var next = ReadClipBounds(other);
            bounds = (Math.Max(bounds.Left, next.Left), Math.Max(bounds.Top, next.Top), Math.Min(bounds.Right, next.Right), Math.Min(bounds.Bottom, next.Bottom));
        }
        return bounds;
    }

    /// <summary>The descriptions of the pictures in a drawing, for the one picture that replaces them.</summary>
    private static string? ReadFilteredDescriptions(OfficeDrawing source) {
        var descriptions = new List<string>();
        Collect(source);
        return descriptions.Count == 0 ? null : string.Join(" ", descriptions);

        void Collect(OfficeDrawing drawing) {
            foreach (OfficeDrawingElement element in drawing.Elements) {
                if (element is OfficeDrawingImage { AltText: string description } && !string.IsNullOrWhiteSpace(description)) descriptions.Add(description);
                else if (element is OfficeDrawingGroup group) Collect(group.InnerDrawing);
                else if (element is OfficeDrawingEffectGroup effect) Collect(effect.InnerDrawing);
            }
        }
    }
}
