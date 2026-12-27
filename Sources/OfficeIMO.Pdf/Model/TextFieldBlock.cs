namespace OfficeIMO.Pdf;

internal sealed class TextFieldBlock : FormFieldBlock {
    public string Value { get; }
    public double FontSize { get; }

    public TextFieldBlock(string name, double? width, double height, string? value, OfficeAlignment alignment, double fontSize, double spacingBefore, double spacingAfter, PdfFormFieldStyle? style = null)
        : base("Text field", name, width, height, alignment, spacingBefore, spacingAfter, style) {
        Guard.Positive(fontSize, nameof(fontSize));
        Value = value ?? string.Empty;
        FontSize = fontSize;
    }
}
