namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    /// <summary>
    /// Adds what the picture of a filter result cannot hold: the text of the element, once per run at the start of its
    /// baseline, and its links. Text inside patterns and masks is only paint, as in a browser.
    /// </summary>
    private static void AddFilteredSemantics(OfficeDrawing source, OfficeTransform placement, OfficeDrawing target) {
        foreach (OfficeDrawingElement element in source.Elements) {
            switch (element) {
                case OfficeDrawingText text:
                    AddText(text.Text, text.X, text.Y + text.Font.Size);
                    break;
                case OfficeDrawingRichText rich:
                    AddText(string.Concat(rich.Runs.Select(run => run.Text)), rich.X, rich.Y + rich.Height);
                    break;
                case OfficeDrawingGroup { ActualText: string actual } group:
                    AddText(actual, group.ActualTextAnchorX, group.ActualTextAnchorY);
                    break;
                case OfficeDrawingGroup group: {
                    OfficeTransform inner = OfficeTransform.Translate(group.X + group.ContentOffsetX, group.Y + group.ContentOffsetY);
                    if (group.FrameTransform.HasValue) inner = inner.Then(group.FrameTransform.Value.CreateDestinationTransform());
                    AddFilteredSemantics(group.InnerDrawing, inner.Then(placement), target);
                    break;
                }
                case OfficeDrawingEffectGroup effect:
                    AddFilteredSemantics(effect.InnerDrawing, effect.Transform.Then(placement), target);
                    break;
                case OfficeDrawingLink link: {
                    var bounds = placement.TransformRectangleBounds(link.X, link.Y, link.Width, link.Height);
                    double left = Math.Max(0D, bounds.Left), top = Math.Max(0D, bounds.Top);
                    double right = Math.Min(target.Width, bounds.Right), bottom = Math.Min(target.Height, bounds.Bottom);
                    if (right > left && bottom > top) target.AddHyperlink(link.Uri, left, top, right - left, bottom - top, link.AltText, link.AltTextTitle);
                    break;
                }
            }
        }

        void AddText(string text, double x, double y) {
            if (string.IsNullOrWhiteSpace(text)) return;
            OfficePoint anchor = placement.TransformPoint(new OfficePoint(x, y));
            target.AddActualTextDrawing(text, new OfficeDrawing(target.Width, target.Height), anchor.X, anchor.Y);
        }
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
