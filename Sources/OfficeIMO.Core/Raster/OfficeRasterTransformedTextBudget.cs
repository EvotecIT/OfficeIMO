namespace OfficeIMO.Drawing;

// Shared by nested canvases and image decoders. Remember the operation's limit so
// sampling buffers admitted by a canvas use the same ceiling as decoded images.
internal sealed class OfficeRasterTransformedTextBudget {
    private const long MaximumEffectTextPlanningVisits = 100_000L;
    private const int MaximumRetainedEffectTextBounds = 250_000;
    private int _retainedEffectTextBounds;
    internal long Pixels;
    internal long IntermediatePixels;
    internal int KnockoutDepth;
    private Dictionary<(OfficeDrawing Content, OfficeDrawingSoftMask? Mask, OfficeFontFaceCollection? Fonts, IOfficeTextShapingProvider? Provider, string? Language,
        double Scale, double ScaleX, double ScaleY), OfficeDrawingRasterRenderer.EffectTextLayerPlan>? _effectTextPlans;
    private long _effectTextPlanningVisits;
    private long _maximumRasterPixels = long.MaxValue;
    private long? _remainingPaintPixels;
    private long _remainingPaintCrossings;

    internal Dictionary<(OfficeDrawing Content, OfficeDrawingSoftMask? Mask, OfficeFontFaceCollection? Fonts, IOfficeTextShapingProvider? Provider, string? Language,
        double Scale, double ScaleX, double ScaleY), OfficeDrawingRasterRenderer.EffectTextLayerPlan> EffectTextPlans =>
        _effectTextPlans ??= new();

    /// <summary>Every enclosing group repeats the bounds of its content, so deep groups around long text are planned again instead of kept.</summary>
    internal bool TryRetainEffectTextBounds(int count) {
        if (count > MaximumRetainedEffectTextBounds - _retainedEffectTextBounds) return false;
        _retainedEffectTextBounds += count;
        return true;
    }

    internal void ChargeEffectTextPlanningVisit() {
        if (_effectTextPlanningVisits >= MaximumEffectTextPlanningVisits)
            throw new NotSupportedException("Effect text planning exceeds the cumulative visit limit.");
        _effectTextPlanningVisits++;
    }

    internal void LimitPaintWork(long outputPixels) {
        // Count actual clipped raster work, preserving the native SVG reader's grammar.
        // Nested effects, patterns, images and text share this operation's budget.
        _remainingPaintPixels = outputPixels > long.MaxValue / 256L ? long.MaxValue : outputPixels * 256L;
        _remainingPaintCrossings = 512_000_000L;
    }

    internal void ChargePaintPixels(long pixels) {
        if (!_remainingPaintPixels.HasValue) return;
        if (pixels < 0L || pixels > _remainingPaintPixels.Value)
            throw new NotSupportedException("Cumulative SVG raster paint area exceeds the image normalization limit.");
        _remainingPaintPixels -= pixels;
    }

    internal void ChargePaintCrossings(long crossings) {
        if (!_remainingPaintPixels.HasValue) return;
        if (crossings < 0L || crossings > _remainingPaintCrossings)
            throw new NotSupportedException("Cumulative SVG contour work exceeds the image normalization limit.");
        _remainingPaintCrossings -= crossings;
    }

    internal long GetRemainingIntermediateSurfacePixels(long maximumRasterPixels) =>
        Math.Min(_maximumRasterPixels, maximumRasterPixels) - IntermediatePixels;

    internal void EnsureIntermediateSurfacePixels(long pixels, long maximumRasterPixels) {
        maximumRasterPixels = Math.Min(_maximumRasterPixels, maximumRasterPixels);
        long consumed = IntermediatePixels;
        if (pixels < 0L || pixels > GetRemainingIntermediateSurfacePixels(maximumRasterPixels)) {
            throw OfficeImageRasterLimit.Exceeded(1D,
                pixels > long.MaxValue - consumed ? long.MaxValue : consumed + pixels,
                maximumRasterPixels,
                OfficeRasterImageEncoder.GetMaximumDimension(OfficeImageExportFormat.Png));
        }
    }

    internal void ChargeIntermediateSurfacePixels(long pixels) =>
        ChargeIntermediateSurfacePixels(pixels, _maximumRasterPixels);

    internal void ChargeIntermediateSurfacePixels(long pixels, long maximumRasterPixels) {
        EnsureIntermediateSurfacePixels(pixels, maximumRasterPixels);
        _maximumRasterPixels = Math.Min(_maximumRasterPixels, maximumRasterPixels);
        IntermediatePixels += pixels;
    }

    private long _remainingReducedSourcePixels = 4L * OfficeRasterReducedDecoder.MaximumSourcePixels;

    /// <summary>
    /// A large image is read again for every placement, so the source pixels of all of them share one limit.
    /// </summary>
    internal bool TryChargeReducedSource(long pixels) {
        if (pixels > _remainingReducedSourcePixels) return false;
        _remainingReducedSourcePixels -= pixels;
        return true;
    }

    private long _remainingReleasedImagePixels = 4L * OfficeRasterReducedDecoder.MaximumSourcePixels;

    /// <summary>
    /// Images return their pixels once they are drawn, so this bounds the work of all of them. Beyond it they add up.
    /// </summary>
    internal bool TryChargeReleasedImage(long pixels) {
        if (pixels > _remainingReleasedImagePixels) return false;
        _remainingReleasedImagePixels -= pixels;
        return true;
    }

    internal void ReleaseIntermediateSurfacePixels(long pixels) => IntermediatePixels -= pixels;
}
