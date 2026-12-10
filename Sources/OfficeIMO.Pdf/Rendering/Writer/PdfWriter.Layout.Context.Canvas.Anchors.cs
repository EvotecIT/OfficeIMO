namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private readonly List<(long ZOrder, string Content)> behindTextCanvases = new();
        private readonly List<(long ZOrder, string Content)> inFrontOfTextCanvases = new();
        private double? paragraphCanvasTop;

        private void RenderParagraphCanvas(PdfCanvasBlock canvas, double top) {
            double? previous = paragraphCanvasTop;
            paragraphCanvasTop = top;
            try { RenderCanvasBlock(canvas); }
            finally { paragraphCanvasTop = previous; }
        }

        private void RenderBehindTextCanvas(PdfCanvasBehindTextItem item) {
            int start = sb.Length;
            RenderCanvasBlock(new PdfCanvasBlock(item.Items));
            string content = sb.ToString(start, sb.Length - start);
            sb.Length = start;
            behindTextCanvases.Add((item.ZOrder, content));
        }

        private void RenderInFrontOfTextCanvas(PdfCanvasInFrontOfTextItem item) {
            int start = sb.Length;
            RenderCanvasBlock(new PdfCanvasBlock(item.Items));
            string content = sb.ToString(start, sb.Length - start);
            sb.Length = start;
            inFrontOfTextCanvases.Add((item.ZOrder, content));
        }

        /// <summary>
        /// Foreground images paint in a final page layer. One that sits below an in-front canvas in z-order
        /// is drawn inline at its place among those canvases instead, so a higher drawing stays on top.
        /// </summary>
        private void InterleaveForegroundImages(List<(long ZOrder, string Content)> layers) {
            long top = layers[layers.Count - 1].ZOrder;
            bool moved = false;
            foreach (PageImage image in currentPage!.Images) {
                if (!image.IsForeground || !string.IsNullOrEmpty(image.InlineDrawToken) || image.ForegroundZOrder >= top) continue;
                image.InlineDrawToken = AllocateInlineImageDrawToken(currentPage);
                layers.Add((image.ForegroundZOrder, image.InlineDrawToken));
                moved = true;
            }
            if (!moved) return;
            var ordered = layers.Select((layer, index) => (layer, index)).OrderBy(item => item.layer.ZOrder).ThenBy(item => item.index)
                .Select(item => item.layer).ToList();
            layers.Clear();
            layers.AddRange(ordered);
        }

        /// <summary>Places deferred behind-text paint under the story's content and in-front paint over it.</summary>
        private void ApplyDeferredTextLayers(bool orderWithForegroundImages = false) {
            if (behindTextCanvases.Count > 0) {
                var behind = new System.Text.StringBuilder();
                foreach (var canvas in behindTextCanvases.OrderBy(item => item.ZOrder)) behind.Append(canvas.Content);
                sb.Insert(0, behind.ToString());
                behindTextCanvases.Clear();
            }
            if (inFrontOfTextCanvases.Count > 0) {
                var layers = inFrontOfTextCanvases.OrderBy(item => item.ZOrder).ToList();
                if (orderWithForegroundImages && currentPage != null) InterleaveForegroundImages(layers);
                foreach (var canvas in layers) sb.Append(canvas.Content);
                inFrontOfTextCanvases.Clear();
            }
        }
    }
}
