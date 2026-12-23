namespace OfficeIMO.Drawing;

internal static partial class OfficeDrawingRasterRenderer {
    /// <summary>Diagnostic code for a group whose backdrop or knockout rules did not fit the raster limits.</summary>
    internal const string GroupSimplifiedCode = "RasterTransparencyGroupSimplified";
    private const int MaximumKnockoutSurfaces = 64;
    // Each level paints its elements up to three times, so nested levels multiply.
    private const int MaximumKnockoutDepth = 2;

    /// <summary>
    /// Renders the surface of an effect group. A group over its backdrop starts from the pixels it covers and has them
    /// removed from the result (ISO 32000-2, 11.4.8), so the caller composites it exactly like an isolated surface.
    /// A knockout group paints each element against the initial backdrop alone (11.4.6).
    /// </summary>
    private static OfficeRasterImage RenderGroupSurface(OfficeRasterCanvas canvas, OfficeDrawingEffectGroup effect,
        OfficeDrawing drawing, OfficeTransform pixelTransform, double scaleX, double scaleY,
        IOfficeRasterImageCodec? imageCodec, long maximumRasterPixels, CancellationToken cancellationToken,
        OfficeRasterExportPlan? allocationPlan, int width, int height) {
        bool knockout = effect.InnerDrawing.KnocksOutEarlierElements && drawing.Elements.Count > 1 && !drawing.PaintsOnlyOpaqueNormal();
        bool overBackdrop = effect.InnerDrawing.CompositesOverBackdrop && !canvas.RendersCoverageOnly;
        OfficeRasterTransformedTextBudget budget = canvas.TransformedTextBudget;
        if (knockout && budget.KnockoutDepth >= MaximumKnockoutDepth) {
            ReportSimplified("Knockout groups are nested more than " + MaximumKnockoutDepth + " deep; the inner ones were painted as ordinary groups.");
            knockout = false;
        }
        if (!knockout && !overBackdrop) return Paint(drawing, null, coverageOnly: false);

        long workingPixels = (long)width * height * (knockout ? 5L : 3L);
        if (workingPixels > budget.GetRemainingIntermediateSurfacePixels(maximumRasterPixels)) {
            ReportSimplified("A transparency group was painted on a transparent surface because its working surfaces exceed the raster limit.");
            return Paint(drawing, null, coverageOnly: false);
        }
        // Every surface has the exact size the caller planned, so their pixels correspond.
        allocationPlan ??= OfficeRasterExportPlanner.Resolve(width, height, OfficeImageExportFormat.Png, new OfficeImageExportOptions {
            Scale = 1D, MaxRasterPixels = maximumRasterPixels, RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw
        });
        long charged = budget.IntermediatePixels;
        canvas.ChargeIntermediateSurfacePixels(workingPixels, maximumRasterPixels);
        if (knockout) budget.KnockoutDepth++;
        try {
            OfficeRasterImage? backdrop = overBackdrop ? canvas.CaptureBackdrop(width, height, pixelTransform) : null;
            OfficeRasterImage result = knockout ? PaintKnockout(backdrop) : PaintOver(drawing, backdrop);
            backdrop?.ReleaseTransientPixels();
            return result;
        } finally {
            if (knockout) budget.KnockoutDepth--;
            // The working surfaces are gone once the group is composed, so they do not add up over the page.
            budget.ReleaseIntermediateSurfacePixels(budget.IntermediatePixels - charged);
        }

        void ReportSimplified(string message) => canvas.DiagnosticSink?.Add(OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Warning, GroupSimplifiedCode, message, canvas.DiagnosticSource, OfficeConversionLossKind.Approximation));

        OfficeRasterImage Paint(OfficeDrawing content, OfficeRasterImage? initial, bool coverageOnly) {
            long before = budget.IntermediatePixels, textBefore = budget.Pixels;
            OfficeRasterImage painted = RenderEffectLayer(content, canvas, scaleX, scaleY, imageCodec, maximumRasterPixels,
                cancellationToken, allocationPlan, initial, coverageOnly);
            // Another pass over the same content reuses what this one needed for nested surfaces.
            if (coverageOnly) {
                budget.ReleaseIntermediateSurfacePixels(budget.IntermediatePixels - before);
                budget.Pixels = textBefore;
            }
            return painted;
        }

        OfficeRasterImage PaintOver(OfficeDrawing content, OfficeRasterImage? initial) {
            if (initial == null) return Paint(content, null, coverageOnly: false);
            // Blending never changes alpha, so painting onto a transparent surface gives the group's own alpha.
            OfficeRasterImage group = Paint(content, null, coverageOnly: true);
            OfficeRasterImage composed = Paint(content, initial, coverageOnly: false);
            RemoveBackdrop(composed, initial, group, cancellationToken);
            group.ReleaseTransientPixels();
            return composed;
        }

        OfficeRasterImage PaintKnockout(OfficeRasterImage? initial) {
            OfficeRasterImage result = OfficeRasterImage.CreateTransient(width, height, background: null);
            IReadOnlyList<OfficeDrawingElement> elements = drawing.Elements;
            int surfaces = 0;
            for (int index = 0; index < elements.Count;) {
                cancellationToken.ThrowIfCancellationRequested();
                // Where opaque Normal paint covers a pixel nothing earlier shows, so a run of it needs one surface.
                bool opaque = OfficeDrawing.PaintsOpaqueNormal(elements[index]);
                bool simplified = !opaque && surfaces >= MaximumKnockoutSurfaces;
                int end = index + 1;
                if (simplified) end = elements.Count;
                else while (opaque && end < elements.Count && OfficeDrawing.PaintsOpaqueNormal(elements[end])) end++;
                OfficeDrawing part = drawing.CreateElementRange(index, end - index);
                index = end;
                surfaces++;
                if (simplified) {
                    ReportSimplified("A knockout group paints more than " + MaximumKnockoutSurfaces +
                        " separately composited elements; the rest were painted over each other.");
                }
                OfficeRasterImage paint = PaintOver(part, initial);
                OfficeRasterImage? coverage = opaque || simplified ? null : Paint(part.CreateCoverageDrawing(), null, coverageOnly: true);
                KnockOut(result, paint, coverage ?? paint, cancellationToken);
                paint.ReleaseTransientPixels();
                coverage?.ReleaseTransientPixels();
            }
            return result;
        }
    }

    // C = Cn + (Cn - C0) * a0 * (1 / ag - 1), where Cn is the composed color, C0 and a0 the initial backdrop, and ag the group alpha.
    private static void RemoveBackdrop(OfficeRasterImage composed, OfficeRasterImage backdrop, OfficeRasterImage group,
        CancellationToken cancellationToken) {
        byte[] target = composed.PixelBuffer, initial = backdrop.PixelBuffer, own = group.PixelBuffer;
        int length = checked(composed.Width * composed.Height * 4);
        for (int offset = 0; offset < length; offset += 4) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            byte alpha = own[offset + 3];
            if (alpha != 0 && alpha != 255) {
                double weight = initial[offset + 3] / 255D * (255D / alpha - 1D);
                for (int channel = offset; channel < offset + 3; channel++) {
                    double value = target[channel] + (target[channel] - initial[channel]) * weight;
                    target[channel] = (byte)Math.Round(Math.Max(0D, Math.Min(255D, value)));
                }
            }
            target[offset + 3] = alpha;
        }
    }

    // The element's coverage removes the earlier paint; its own color and alpha then take that place.
    private static void KnockOut(OfficeRasterImage target, OfficeRasterImage paint, OfficeRasterImage coverage,
        CancellationToken cancellationToken) {
        byte[] result = target.PixelBuffer, source = paint.PixelBuffer, shape = coverage.PixelBuffer;
        int length = checked(target.Width * target.Height * 4);
        for (int offset = 0; offset < length; offset += 4) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            double alpha = source[offset + 3];
            double covered = Math.Max(shape[offset + 3], alpha) / 255D;
            if (covered <= 0D) continue;
            double kept = result[offset + 3] * (1D - covered);
            double total = kept + alpha;
            for (int channel = offset; total > 0D && channel < offset + 3; channel++) {
                result[channel] = (byte)Math.Round((result[channel] * kept + source[channel] * alpha) / total);
            }
            result[offset + 3] = (byte)Math.Round(Math.Min(255D, total));
        }
    }
}
