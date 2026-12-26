namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private readonly HtmlRenderLengthExpressionCache _lengthExpressions = new();

    // Everything a relative length can depend on besides the element's own font size and its reference.
    internal readonly record struct LengthContext(double RootFontSize, double ViewportWidth, double ViewportHeight,
        double ContainerWidth, double ContainerHeight, double CharacterAdvance, bool UprightVerticalText);

    internal LengthContext CurrentLengthContext => new(_rootFontSize, _viewportWidth, _viewportHeight,
        _activeContainerWidth, _activeContainerHeight, _activeCharacterAdvance, _activeUprightVerticalText);

    private bool TryResolveLength(string? value, double reference, double fontSize, double rootFontSize, out double result) =>
        TryResolveLength(value, reference, fontSize, rootFontSize, out result, out _);

    private bool TryResolveLength(
        string? value,
        double reference,
        double fontSize,
        double rootFontSize,
        out double result,
        out bool isCalculated) {
        if (!HtmlRenderCssValues.TryLength(
            value,
            reference,
            fontSize,
            rootFontSize,
            _viewportWidth,
            _viewportHeight,
            _activeContainerWidth,
            _activeContainerHeight,
            out result,
            out isCalculated,
            _activeCharacterAdvance, _activeUprightVerticalText, _lengthExpressions)) return false;
        result = HtmlRenderCssValues.LayoutLength(result);
        return true;
    }
}
