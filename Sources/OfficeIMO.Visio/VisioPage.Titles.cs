namespace OfficeIMO.Visio;

public partial class VisioPage {
    /// <summary>Adds a centered title near the top of the page with physical dimensions.</summary>
    public VisioShape AddTitle(string text, string id = "title", OfficeLength? height = null, OfficeLength? topMargin = null, Action<VisioShape>? configure = null) {
        OfficeLength titleHeight = height ?? OfficeLength.Inches(0.5);
        OfficeLength margin = topMargin ?? OfficeLength.Inches(0.35);
        ArgumentOutOfRangeException.ThrowIfLessThanOrEqual(titleHeight, OfficeLength.Zero, nameof(height));
        ArgumentOutOfRangeException.ThrowIfLessThan(margin, OfficeLength.Zero, nameof(topMargin));
        OfficeLength width = OfficeLength.Inches(Math.Max(1, WidthInches - 0.7));
        VisioShape shape = AddTextBox(id, OfficeLength.Inches(WidthInches / 2),
            OfficeLength.Inches(HeightInches - margin.ToInches() - titleHeight.ToInches() / 2), width, titleHeight, text);
        shape.TextStyle = new VisioTextStyle {
            FontSizePoints = 22, Bold = true,
            HorizontalAlignment = OfficeAlignment.Center,
            VerticalAlignment = OfficeTextVerticalAlignment.Center
        };
        configure?.Invoke(shape);
        return shape;
    }
}
