using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeDrawingSvgExporter {
    // The raster painter lays out, shapes and decorates the text, and reports what it would paint. The outlines
    // therefore have the wrapping, line positions, fallback faces and decoration lines of the raster output.
    // Text without a complete outline is left to the caller, which writes it as text with its font.
    private static bool TryAppendTextOutlines(StringBuilder output, OfficeDrawingText text, OfficeRasterCanvas metrics,
        OfficeDrawingRasterRenderOptions rasterOptions, string idPrefix, ref int clipPathId) {
        string? clipId = null;
        string? clipDefinition = null;
        if (text.TextDirection == OfficeTextDirection.TopToBottom) {
            var (x, y, width, height) = OfficeDrawingRasterRenderer.ResolveTextContentRectangle(text, 1D);
            if (width > 0D && height > 0D) {
                clipId = idPrefix + "officeimo-text-clip-" + (clipPathId + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
                var definition = new StringBuilder("<defs><clipPath id=\"").Append(clipId).Append("\"><rect")
                    .AppendNumberAttribute("x", x).AppendNumberAttribute("y", y)
                    .AppendNumberAttribute("width", width).AppendNumberAttribute("height", height);
                string? frame = OfficeSvgFormatting.FormatImageFrameTransform(text.CreateFrameTransform());
                if (!string.IsNullOrWhiteSpace(frame)) definition.AppendAttribute("transform", frame);
                clipDefinition = definition.Append("/></clipPath></defs>").ToString();
            }
        }
        bool written = TryAppendTextOutlines(output, text.Text, metrics, rasterOptions, clipDefinition, clipId, (canvas, scale) => {
            bool preserve = canvas.PreservePaintedGlyphOrder;
            canvas.PreservePaintedGlyphOrder = text.PreservesPaintedGlyphs;
            try {
                OfficeDrawingRasterRenderer.RenderText(canvas, text, scale, long.MaxValue);
            } finally {
                canvas.PreservePaintedGlyphOrder = preserve;
            }
        }, text);
        if (written && clipId != null) clipPathId++;
        return written;
    }

    private static bool TryAppendTextOutlines(StringBuilder output, OfficeDrawingRichText text, OfficeRasterCanvas metrics,
        OfficeDrawingRasterRenderOptions rasterOptions) =>
        TryAppendTextOutlines(output, text.PlainText, metrics, rasterOptions, null, null,
            (canvas, scale) => OfficeDrawingRasterRenderer.RenderRichText(canvas, text, scale), null);

    private static bool TryAppendTextOutlines(StringBuilder output, string label, OfficeRasterCanvas metrics,
        OfficeDrawingRasterRenderOptions rasterOptions, string? definitions, string? clipId,
        Action<OfficeRasterCanvas, double> paint, OfficeDrawingText? stroked) {
        if (metrics.Fonts is not { Faces.Count: > 0 }) return false;
        // Raster output keeps text and lines at least one pixel high. SVG can be enlarged, so an export
        // smaller than its drawing doesn't thicken them.
        double scale = Math.Max(1D, rasterOptions.Scale);
        if (TryAppend(output, metrics, out bool approximated)) {
            if (approximated || metrics.CapturedVerticalFallback) OfficeRasterCanvas.ReportTextShapingFallback(
                rasterOptions.DiagnosticSink, rasterOptions.DiagnosticSource, incomplete: metrics.CapturedVerticalFallback);
            return true;
        }
        OfficeRasterCanvas shaping = metrics.WithManagedTextShaping();
        return approximated && !ReferenceEquals(shaping, metrics) && TryAppend(output, shaping, out _);

        bool TryAppend(StringBuilder target, OfficeRasterCanvas canvas, out bool approximatedShaping) {
            int start = target.Length;
            int role = -1;
            OfficeRichTextSegment? link = null;
            bool linked = false;
            // Laid-out blocks have no pen in raster output. They stay text, which can be stroked.
            bool strokes = stroked?.OutlineStrokeColor == null;
            void Begin() {
                if (role < 0) {
                    // Whether vertical text could be shaped is known before its first glyph is painted.
                    bool clipped = clipId != null && !canvas.CapturedVerticalFallback;
                    if (clipped) target.Append(definitions);
                    target.Append("<g");
                    if (clipped) target.AppendClipPathReference(clipId!);
                    role = target.Length;
                    target.AppendAttribute("role", "img").AppendAttribute("aria-label", label).Append('>');
                }
                OfficeRichTextSegment? segment = canvas.CapturedTextSegment;
                if (ReferenceEquals(segment, link)) return;
                if (link != null) target.Append("</a>");
                link = segment != null && OfficeTextBlockRenderer.AppendSvgRichTextLinkStart(target, segment.LinkUri, segment.Text) ? segment : null;
                linked |= link != null;
            }
            bool complete = canvas.TryCaptureTextPaint(() => paint(canvas, scale), (contours, color) => {
                Begin();
                if (!AppendOutlinePath(target, contours, scale, canvas.CancellationToken)) return;
                target.AppendAttribute("fill-rule", "nonzero").AppendPaintAttribute("fill", color).Append("/>");
            }, (contours, color) => {
                strokes = true;
                Begin();
                if (!AppendOutlinePath(target, contours, scale, canvas.CancellationToken)) return;
                target.AppendAttribute("fill", "none");
                AppendTextStrokeAttributes(target, color, stroked!.OutlineStrokeWidth, stroked.OutlineStrokeDashPattern,
                    stroked.OutlineStrokeDashOffset, stroked.OutlineStrokeLineCap, stroked.OutlineStrokeLineJoin, stroked.OutlineStrokeMiterLimit);
                target.Append("/>");
            }, out approximatedShaping);
            complete &= strokes;
            if (!complete || role < 0) {
                target.Length = start;
                return complete;
            }
            if (link != null) target.Append("</a>");
            target.Append("</g>");
            // An image has no parts for assistive technology, so a block with links is a group instead.
            if (linked) target.Replace("role=\"img\"", "role=\"group\"", role, " role=\"img\"".Length);
            return true;
        }
    }

    private static bool AppendOutlinePath(StringBuilder output, IReadOnlyList<List<OfficePoint>> contours, double scale, CancellationToken token) {
        bool started = false;
        foreach (List<OfficePoint> contour in contours) {
            token.ThrowIfCancellationRequested();
            if (contour.Count < 3) continue;
            if (!started) output.Append("<path d=\"");
            started = true;
            for (int index = 0; index < contour.Count; index++) {
                output.Append(index == 0 ? 'M' : 'L').AppendNumber(contour[index].X / scale)
                    .Append(' ').AppendNumber(contour[index].Y / scale).Append(' ');
            }
            output.Append('Z');
        }
        if (started) output.Append('"');
        return started;
    }
}
