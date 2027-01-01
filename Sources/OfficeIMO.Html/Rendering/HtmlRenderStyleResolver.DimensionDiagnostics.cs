namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private readonly HashSet<IElement> _reportedIntrinsicDimensions = new HashSet<IElement>();
    private static readonly string[] IntrinsicDimensionProperties = { "width", "min-width", "max-width", "height", "min-height", "max-height" };

    private void ReportUnsupportedIntrinsicDimensions(
        IElement element, HtmlComputedStyle computed, HtmlRenderBoxStyle style, HtmlRenderBoxStyle? parent, bool pseudoElement) {
        if (!AcceptsBoxDimensions(element, style, parent, pseudoElement) || _reportedIntrinsicDimensions.Contains(element)) return;
        List<string>? details = null;
        foreach (string property in IntrinsicDimensionProperties) {
            if (property.EndsWith("width", StringComparison.Ordinal)
                && style.Display is "table-row" or "table-row-group" or "table-header-group" or "table-footer-group") continue;
            if (property.EndsWith("height", StringComparison.Ordinal)
                && style.Display is "table-column" or "table-column-group") continue;
            string value = computed.GetValue(property).Trim();
            if (property == "width" && style.IntrinsicWidth.HasValue
                || property == "min-width" && style.IntrinsicMinWidth.HasValue
                || property == "max-width" && style.IntrinsicMaxWidth.HasValue
                || property == "height" && style.IntrinsicHeight
                || property == "min-height" && style.IntrinsicMinHeight
                || property == "max-height" && style.IntrinsicMaxHeight) continue;
            if (IsIntrinsicSize(value)) {
                (details ??= new List<string>()).Add(property + "=" + value.ToLowerInvariant());
            }
        }
        if (details != null) ReportUnsupportedIntrinsicDimensions(element, string.Join(";", details));
    }

    internal void ReportUnsupportedIntrinsicDimensions(IElement element, string detail) {
        if (!_reportedIntrinsicDimensions.Add(element)) return;
        _diagnostics.Add("OfficeIMO.Html", HtmlRenderDiagnosticCodes.IntrinsicSizeUnsupported,
            "An intrinsic box-size value used auto sizing or omitted its minimum or maximum constraint.",
            OfficeDiagnosticSeverity.Warning, DescribeSource(element), detail, OfficeConversionLossKind.Approximation);
    }
}
