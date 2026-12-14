namespace OfficeIMO.Pdf;

internal sealed class TextFieldBlock : IPdfBlock {
    public string Name { get; }
    public double Width { get; }
    public double Height { get; }
    public string Value { get; }
    public OfficeAlignment Alignment { get; }
    public double FontSize { get; }
    public double SpacingBefore { get; }
    public double SpacingAfter { get; }
    public PdfFormFieldStyle Style { get; }

    public TextFieldBlock(string name, double width, double height, string? value, OfficeAlignment alignment, double fontSize, double spacingBefore, double spacingAfter, PdfFormFieldStyle? style = null) {
        Guard.NotNullOrWhiteSpace(name, nameof(name));
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));
        alignment = Guard.LeftCenterRightAlign(alignment, nameof(alignment), "Text field");
        Guard.Positive(fontSize, nameof(fontSize));
        Guard.NonNegative(spacingBefore, nameof(spacingBefore));
        Guard.NonNegative(spacingAfter, nameof(spacingAfter));

        Name = name;
        Width = width;
        Height = height;
        Value = value ?? string.Empty;
        Alignment = alignment;
        FontSize = fontSize;
        SpacingBefore = spacingBefore;
        SpacingAfter = spacingAfter;
        Style = style?.Clone() ?? new PdfFormFieldStyle();
    }
}
