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
        bool written = TryAppendTextOutlines(output, metrics, rasterOptions, clipDefinition, clipId, (canvas, scale) => {
            bool preserve = canvas.PreservePaintedGlyphOrder;
            canvas.PreservePaintedGlyphOrder = text.PreservesPaintedGlyphs;
            try {
                OfficeDrawingRasterRenderer.RenderText(canvas, text, scale, long.MaxValue);
                return text.Text;
            } finally {
                canvas.PreservePaintedGlyphOrder = preserve;
            }
        }, text);
        if (written && clipId != null) clipPathId++;
        return written;
    }

    private static bool TryAppendTextOutlines(StringBuilder output, OfficeDrawingRichText text, OfficeRasterCanvas metrics,
        OfficeDrawingRasterRenderOptions rasterOptions) =>
        TryAppendTextOutlines(output, metrics, rasterOptions, null, null, (canvas, scale) => {
            OfficeDrawingRasterRenderer.RenderRichText(canvas, text, scale);
            return text.PlainText;
        }, null);

    /// <summary>
    /// Draws the text that <paramref name="paint"/> paints on a raster canvas as outlines, for SVG that isn't written from a drawing.
    /// The painter clips to <paramref name="clip"/> and returns the text it painted, which describes the outlines.
    /// Shapes wholly outside the clip are left out, and the SVG has the clip only when a shape crosses it.
    /// </summary>
    /// <param name="output">Receives the outlines.</param>
    /// <param name="metrics">Canvas with the fonts and the shaper of the text.</param>
    /// <param name="paint">Paints the text.</param>
    /// <param name="clip">The frame that hides what lies outside it.</param>
    /// <param name="clipId">Id for the clip, unique in the document.</param>
    /// <param name="shapes">Defines repeated shapes once, or null to write every outline in place.</param>
    /// <param name="diagnostics">Receives what the outlines approximate.</param>
    /// <param name="diagnosticSource">Location to report.</param>
    /// <returns><see langword="false"/> when some of the text has no outline. Nothing is written then.</returns>
    internal static bool TryAppendTextOutlines(StringBuilder output, OfficeRasterCanvas metrics,
        Func<OfficeRasterCanvas, string> paint, (double X, double Y, double Width, double Height) clip, string clipId,
        OfficeSvgOutlineShapes? shapes = null, ICollection<OfficeDiagnostic>? diagnostics = null, string? diagnosticSource = null) =>
        TryAppendTextOutlines(output, metrics,
            new OfficeDrawingRasterRenderOptions { DiagnosticSink = diagnostics, DiagnosticSource = diagnosticSource }, null, clipId,
            (canvas, _) => paint(canvas), null, clip, shapes);

    private static bool TryAppendTextOutlines(StringBuilder output, OfficeRasterCanvas metrics,
        OfficeDrawingRasterRenderOptions rasterOptions, string? definitions, string? clipId,
        Func<OfficeRasterCanvas, double, string> paint, OfficeDrawingText? stroked,
        (double X, double Y, double Width, double Height)? inkClip = null, OfficeSvgOutlineShapes? shapes = null) {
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
            int attributes = -1;
            string label = string.Empty;
            OfficeRichTextSegment? link = null;
            bool linked = false;
            // Laid-out blocks have no pen in raster output. They stay text, which can be stroked.
            bool strokes = stroked?.OutlineStrokeColor == null;
            void Begin() {
                if (attributes < 0) {
                    // Whether vertical text could be shaped is known before its first glyph is painted.
                    bool clipped = definitions != null && !canvas.CapturedVerticalFallback;
                    if (clipped) target.Append(definitions);
                    target.Append("<g");
                    if (clipped) target.AppendClipPathReference(clipId!);
                    attributes = target.Length;
                    target.Append('>');
                }
                OfficeRichTextSegment? segment = canvas.CapturedTextSegment;
                if (ReferenceEquals(segment, link)) return;
                if (link != null) target.Append("</a>");
                link = segment != null && OfficeTextBlockRenderer.AppendSvgRichTextLinkStart(target, segment.LinkUri, segment.Text) ? segment : null;
                linked |= link != null;
            }
            bool overflows = false;
            bool complete = canvas.TryCaptureTextPaint(() => label = paint(canvas, scale), (contours, color) => {
                if (inkClip is { } bounds && (contours = KeepVisible(contours, bounds, ref overflows)).Count == 0) return;
                Begin();
                if (shapes != null) {
                    shapes.AppendFill(target, contours, scale, color, canvas.CancellationToken);
                    return;
                }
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
            if (!complete || attributes < 0) {
                target.Length = start;
                return complete;
            }
            if (link != null) target.Append("</a>");
            target.Append("</g>");
            // An image has no parts for assistive technology, so a block with links is a group instead.
            target.Insert(attributes, new StringBuilder().AppendAttribute("role", linked ? "group" : "img").AppendAttribute("aria-label", label).ToString());
            if (overflows && inkClip is { } clip) {
                var opening = new StringBuilder().AppendRectClipPathDefinition(clipId!, clip.X, clip.Y, clip.Width, clip.Height);
                target.Insert(start, opening.Append("<g").AppendClipPathReference(clipId!).Append('>').ToString()).Append("</g>");
            }
            return true;
        }
    }

    // Leaves out the contours that a clip hides entirely, and tells whether the clip cuts any of the others.
    private static IReadOnlyList<List<OfficePoint>> KeepVisible(IReadOnlyList<List<OfficePoint>> contours,
        (double X, double Y, double Width, double Height) clip, ref bool crosses) {
        List<List<OfficePoint>>? visible = null;
        double clipRight = clip.X + clip.Width, clipBottom = clip.Y + clip.Height;
        for (int index = 0; index < contours.Count; index++) {
            double left = double.PositiveInfinity, top = double.PositiveInfinity;
            double right = double.NegativeInfinity, bottom = double.NegativeInfinity;
            foreach (OfficePoint point in contours[index]) {
                left = Math.Min(left, point.X);
                right = Math.Max(right, point.X);
                top = Math.Min(top, point.Y);
                bottom = Math.Max(bottom, point.Y);
            }
            if (right <= clip.X || bottom <= clip.Y || left >= clipRight || top >= clipBottom) {
                visible ??= contours.Take(index).ToList();
                continue;
            }
            crosses |= left < clip.X || top < clip.Y || right > clipRight || bottom > clipBottom;
            visible?.Add(contours[index]);
        }
        return visible ?? contours;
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
