namespace OfficeIMO.Pdf;

internal sealed class ChoiceFieldBlock : FormFieldBlock {
    public IReadOnlyList<string> Options { get; }
    public string Value { get; }
    public IReadOnlyList<string> Values { get; }
    public double FontSize { get; }
    public bool IsComboBox { get; }
    public bool AllowsMultipleSelection { get; }

    public ChoiceFieldBlock(string name, IEnumerable<string> options, string? value, double? width, double height, OfficeAlignment alignment, double fontSize, double spacingBefore, double spacingAfter, bool isComboBox, PdfFormFieldStyle? style = null)
        : this(name, options, value is null ? null : new[] { value }, width, height, alignment, fontSize, spacingBefore, spacingAfter, isComboBox, allowsMultipleSelection: false, style) {
    }

    public ChoiceFieldBlock(string name, IEnumerable<string> options, IEnumerable<string>? values, double? width, double height, OfficeAlignment alignment, double fontSize, double spacingBefore, double spacingAfter, bool isComboBox, bool allowsMultipleSelection, PdfFormFieldStyle? style = null)
        : base("Choice field", name, width, height, alignment, spacingBefore, spacingAfter, style) {
        Guard.NotNull(options, nameof(options));
        Guard.Positive(fontSize, nameof(fontSize));
        if (allowsMultipleSelection && isComboBox) {
            throw new ArgumentException("PDF multi-select choice fields must be list boxes, not combo boxes.", nameof(isComboBox));
        }

        var normalizedOptions = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (string? option in options) {
            Guard.NotNullOrWhiteSpace(option, nameof(options));
            if (!seen.Add(option!)) {
                throw new ArgumentException("PDF choice field options must be unique.", nameof(options));
            }

            normalizedOptions.Add(option!);
        }

        if (normalizedOptions.Count == 0) {
            throw new ArgumentException("PDF choice field requires at least one option.", nameof(options));
        }

        bool allowsCustomScalarValue = isComboBox && !allowsMultipleSelection && Style.IsEditableChoice;
        List<string> selectedValues = NormalizeSelectedValues(values, normalizedOptions, seen, allowsMultipleSelection, allowsCustomScalarValue);
        if (!allowsMultipleSelection && selectedValues.Count != 1) {
            throw new ArgumentException("PDF scalar choice field must have exactly one selected value.", nameof(values));
        }

        Options = normalizedOptions.AsReadOnly();
        Values = selectedValues.AsReadOnly();
        Value = Values[0];
        FontSize = fontSize;
        IsComboBox = isComboBox;
        AllowsMultipleSelection = allowsMultipleSelection;
    }

    private static List<string> NormalizeSelectedValues(IEnumerable<string>? values, List<string> options, HashSet<string> optionSet, bool allowsMultipleSelection, bool allowsCustomScalarValue) {
        if (values is null) {
            return new List<string> { options[0] };
        }

        var selected = new List<string>();
        var selectedSet = new HashSet<string>(StringComparer.Ordinal);
        foreach (string? value in values) {
            Guard.NotNullOrWhiteSpace(value, nameof(values));
            if (!allowsCustomScalarValue && !optionSet.Contains(value!)) {
                throw new ArgumentException("PDF choice field values must match the provided options.", nameof(values));
            }

            if (!selectedSet.Add(value!)) {
                throw new ArgumentException("PDF choice field selected values must be unique.", nameof(values));
            }

            selected.Add(value!);
        }

        if (selected.Count == 0) {
            throw new ArgumentException("PDF choice field requires at least one selected value.", nameof(values));
        }

        if (!allowsMultipleSelection && selected.Count > 1) {
            throw new ArgumentException("PDF scalar choice field cannot contain multiple selected values.", nameof(values));
        }

        return selected;
    }
}
