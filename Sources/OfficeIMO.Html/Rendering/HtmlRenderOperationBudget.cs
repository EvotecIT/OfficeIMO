using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed class HtmlRenderOperationBudget {
    internal System.Runtime.CompilerServices.ConditionalWeakTable<string,
        Dictionary<(string? Family, OfficeFontFaceDescriptor Descriptor), bool>> ColorGlyphChecks { get; } = new();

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
