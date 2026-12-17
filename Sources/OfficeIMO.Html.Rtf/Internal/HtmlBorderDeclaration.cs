namespace OfficeIMO.Html;

internal sealed class HtmlBorderDeclaration {
    internal RtfBorderStyle Style { get; set; } = RtfBorderStyle.Single;

    internal int? Width { get; set; }

    internal RtfColor? Color { get; set; }
}
