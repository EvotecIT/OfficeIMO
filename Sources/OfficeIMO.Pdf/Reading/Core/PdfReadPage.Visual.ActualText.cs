using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    private sealed class ActualTextReplayFrame {
        internal ActualTextReplayFrame(TextContentParser.DrawingActualTextScope scope, OfficeDrawing drawing) {
            Scope = scope; Drawing = drawing;
        }
        internal TextContentParser.DrawingActualTextScope Scope { get; }
        internal OfficeDrawing Drawing { get; }
    }

    /// <summary>Replays paint in its original order, inside its closed replacement scopes and its text clips.</summary>
    private void ReplayDrawingElements(OfficeDrawing drawing, double pageHeight, List<PdfPageDrawingElement> elements,
        List<TextContentParser.DrawingScope> drawingScopes, PageContentBudget pageContentBudget,
        Action<OfficeDrawing, PdfPageDrawingElement> paint, CancellationToken cancellationToken) {
        List<PdfPageDrawingElement> authored = elements;
        elements = PaintPatternText(drawing, pageHeight, authored, pageContentBudget);
        if (drawingScopes.Count == 0 || elements.Any(static element => element.ContentOrderKey == null)) {
            if (drawingScopes.OfType<TextContentParser.DrawingTextClipScope>().Any()) {
                pageContentBudget.RecordRenderDegradation(PdfRenderCapabilities.TextClippingId, "paint without a source position");
            }
            for (int index = 0; index < elements.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                int shared = PaintSharedClip(drawing, elements, index, paint, cancellationToken);
                if (shared > 0) index += shared - 1;
                else paint(drawing, TakeElement(index));
            }
            return;
        }

        List<TextContentParser.DrawingActualTextScope> scopes = drawingScopes.OfType<TextContentParser.DrawingActualTextScope>().ToList();
        TextContentParser.DrawingTextClipScope[] clipScopes = drawingScopes.OfType<TextContentParser.DrawingTextClipScope>().ToArray();
        TextClipReplay? textClips = clipScopes.Length == 0 ? null
            : new TextClipReplay(drawing, pageHeight, authored, clipScopes, pageContentBudget);
        scopes.Sort(static (left, right) => {
            int order = left.Start.CompareTo(right.Start);
            return order != 0 ? order : right.End.CompareTo(left.End);
        });
        var stack = new Stack<ActualTextReplayFrame>();
        int nextScope = 0;
        for (int index = 0; index < elements.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfPageDrawingElement element = textClips == null ? TakeElement(index) : elements[index];
            PdfContentOrderKey key = element.ContentOrderKey!;
            while (stack.Count > 0 && stack.Peek().Scope.End.CompareTo(key) <= 0) CloseScope();
            while (nextScope < scopes.Count && scopes[nextScope].Start.CompareTo(key) < 0) {
                TextContentParser.DrawingActualTextScope scope = scopes[nextScope++];
                if (scope.End.CompareTo(key) <= 0) continue;
                // Locally balanced scopes are nested or disjoint. Never relabel crossing/unowned paint.
                if (stack.Count > 0 && scope.End.CompareTo(stack.Peek().Scope.End) > 0) continue;
                if (stack.Count >= _limits.MaxContentNestingDepth)
                    throw PdfReadLimit.Exceeded(nameof(_limits.MaxContentNestingDepth), _limits.MaxContentNestingDepth, (long)stack.Count + 1);
                OfficeDrawing parent = stack.Count > 0 ? stack.Peek().Drawing : drawing;
                var child = new OfficeDrawing(drawing.Width, drawing.Height);
                child.Fonts.AddRange(parent.Fonts);
                stack.Push(new ActualTextReplayFrame(scope, child));
            }
            OfficeDrawing destination = stack.Count > 0 ? stack.Peek().Drawing : drawing;
            if (textClips == null) paint(destination, element);
            else textClips.Paint(destination, element, paint);
        }
        while (stack.Count > 0) CloseScope();
        textClips?.Flush();

        // The drawing holds its own copy of the geometry, so a painted element need not stay beside it.
        PdfPageDrawingElement TakeElement(int index) {
            PdfPageDrawingElement element = elements[index];
            elements[index] = null!;
            return element;
        }

        void CloseScope() {
            cancellationToken.ThrowIfCancellationRequested();
            textClips?.Flush();
            ActualTextReplayFrame frame = stack.Pop();
            OfficeDrawing parent = stack.Count > 0 ? stack.Peek().Drawing : drawing;
            if (frame.Drawing.Elements.Count == 0) return;
            if (IsActualTextPaint(frame.Drawing, frame.Scope.Owner.HasVisibleDrawingText, cancellationToken)) {
                parent.AddActualTextDrawing(frame.Scope.Text, frame.Drawing,
                    frame.Scope.Owner.DrawingAnchorX, frame.Scope.Owner.DrawingAnchorY);
            } else {
                parent.AddDrawingForClippedRendering(frame.Drawing, 0D, 0D, null);
            }
        }
    }

    private static bool IsActualTextPaint(OfficeDrawing drawing, bool allowText, CancellationToken cancellationToken) {
        bool hasPaint = false;
        foreach (OfficeDrawingElement element in drawing.Elements) {
            cancellationToken.ThrowIfCancellationRequested();
            switch (element) {
                case OfficeDrawingShape:
                case OfficeDrawingText when allowText:
                    hasPaint = true;
                    break;
                case OfficeDrawingGroup group:
                    if (!IsActualTextPaint(group.InnerDrawing, allowText, cancellationToken)) return false;
                    hasPaint = true;
                    break;
                case OfficeDrawingEffectGroup effect:
                    if (!IsActualTextPaint(effect.InnerDrawing, allowText, cancellationToken)) return false;
                    hasPaint = true;
                    break;
                default:
                    return false;
            }
        }
        return hasPaint;
    }
}
