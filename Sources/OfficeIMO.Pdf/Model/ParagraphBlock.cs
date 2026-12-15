namespace OfficeIMO.Pdf;

internal sealed class ParagraphBlock : IPdfBlock {
    public string Text { get; }
    public OfficeAlignment Alignment { get; }
    public global::OfficeIMO.OfficeColor? Color { get; }
    public ParagraphBlock(string text, OfficeAlignment alignment, global::OfficeIMO.OfficeColor? color) { Text = text; Alignment = alignment; Color = color; }
}
