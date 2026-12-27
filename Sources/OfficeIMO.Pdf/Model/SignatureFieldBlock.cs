namespace OfficeIMO.Pdf;

internal sealed class SignatureFieldBlock : FormFieldBlock {
    public SignatureFieldBlock(string name, double? width, double height, OfficeAlignment alignment, double spacingBefore, double spacingAfter, PdfFormFieldStyle? style = null)
        : base("Signature field", name, width, height, alignment, spacingBefore, spacingAfter, style) {
    }
}
