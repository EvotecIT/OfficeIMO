using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed class HtmlRenderOperationBudget {
    internal System.Runtime.CompilerServices.ConditionalWeakTable<string,
        Dictionary<(string? Family, OfficeFontFaceDescriptor Descriptor), bool>> ColorGlyphChecks { get; } = new();

    // The initial layout and two ordinary print-fitting retries can each draw a full page set.
    // Extra convergence passes share the remaining work. Reusing an existing bitmap costs no raster work.
    internal double RemainingEffectPixels { get; private set; } = 3D * HtmlRenderLayoutEngine.MaximumEffectDocumentPixels;

    internal bool TryReserveEffectWork(double pixels) {
        if (pixels > RemainingEffectPixels) return false;
        RemainingEffectPixels -= pixels;
        return true;
    }

    internal long LayoutOperations { get; private set; }
    internal long BackgroundImageTiles { get; private set; }

    internal void ChargeLayoutOperations(long count, int limit, string source) {
        if (count < 0L || LayoutOperations > limit - count) {
            LayoutOperations = (long)limit + 1L;
        } else {
            LayoutOperations += count;
        }
        if (LayoutOperations > limit) {
            throw HtmlDomLimit.Exceeded(
                HtmlRenderDiagnosticCodes.LayoutOperationLimitExceeded,
                "HTML layout exceeded the configured operation limit at " + source + ".",
                nameof(HtmlRenderOptions.MaxLayoutOperations),
                LayoutOperations,
                limit);
        }
    }

    internal bool TryReserveBackgroundImageTiles(long count, int limit) {
        if (count <= 0L || BackgroundImageTiles > limit - count) return false;
        BackgroundImageTiles += count;
        return true;
    }
}
