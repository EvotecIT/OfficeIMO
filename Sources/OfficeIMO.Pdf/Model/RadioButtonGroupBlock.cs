namespace OfficeIMO.Pdf;

internal sealed class RadioButtonGroupBlock : FormFieldBlock {
    public IReadOnlyList<string> Options { get; }
    public string Value { get; }
    public double Size { get; }
    public double Gap { get; }
    public override double Height => Options.Count * Size + Math.Max(0, Options.Count - 1) * Gap;

    public RadioButtonGroupBlock(string name, IEnumerable<string> options, string? value, double size, double gap, OfficeAlignment alignment, double spacingBefore, double spacingAfter, PdfFormFieldStyle? style = null)
        : base("Radio button group", name, size, size, alignment, spacingBefore, spacingAfter, style) {
        Guard.NotNull(options, nameof(options));
        Guard.NonNegative(gap, nameof(gap));

        var normalizedOptions = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (string? option in options) {
            Guard.NotNullOrWhiteSpace(option, nameof(options));
            if (string.Equals(option, "Off", StringComparison.Ordinal)) {
                throw new ArgumentException("PDF radio button option value cannot be Off.", nameof(options));
            }

            ValidateAsciiPdfNameValue(option!, nameof(options));
            if (!seen.Add(option!)) {
                throw new ArgumentException("PDF radio button options must be unique.", nameof(options));
            }

            normalizedOptions.Add(option!);
        }

        if (normalizedOptions.Count == 0) {
            throw new ArgumentException("PDF radio button group requires at least one option.", nameof(options));
        }

        string selectedValue = value ?? normalizedOptions[0];
        Guard.NotNullOrWhiteSpace(selectedValue, nameof(value));
        if (!seen.Contains(selectedValue)) {
            throw new ArgumentException("PDF radio button value must match the provided options.", nameof(value));
        }

        Options = normalizedOptions.AsReadOnly();
        Value = selectedValue;
        Size = size;
        Gap = gap;
    }

    private static void ValidateAsciiPdfNameValue(string value, string paramName) {
        for (int i = 0; i < value.Length; i++) {
            if (value[i] > 0x7E) {
                throw new ArgumentException("PDF radio button option values must contain only ASCII PDF name characters.", paramName);
            }
        }
    }
}
