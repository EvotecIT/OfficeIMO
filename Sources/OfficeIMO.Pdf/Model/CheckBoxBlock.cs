namespace OfficeIMO.Pdf;

internal sealed class CheckBoxBlock : FormFieldBlock {
    public bool IsChecked { get; }
    public string CheckedValueName { get; }

    public CheckBoxBlock(string name, bool isChecked, double size, OfficeAlignment alignment, double spacingBefore, double spacingAfter, string checkedValueName, PdfFormFieldStyle? style = null)
        : base("Check box", name, size, size, alignment, spacingBefore, spacingAfter, style) {
        Guard.NotNullOrWhiteSpace(checkedValueName, nameof(checkedValueName));
        if (string.Equals(checkedValueName, "Off", StringComparison.Ordinal)) {
            throw new ArgumentException("Check box selected value name cannot be Off.", nameof(checkedValueName));
        }

        IsChecked = isChecked;
        CheckedValueName = checkedValueName;
    }
}
