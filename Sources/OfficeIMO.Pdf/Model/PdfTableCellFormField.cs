namespace OfficeIMO.Pdf;

/// <summary>
/// Represents a simple AcroForm text or choice field rendered inside a PDF table cell.
/// </summary>
public sealed class PdfTableCellFormField {
    private readonly PdfFormFieldStyle _style;

    private PdfTableCellFormField(
        PdfTableCellFormFieldKind kind,
        string name,
        double width,
        double height,
        double fontSize,
        string? value,
        System.Collections.Generic.IEnumerable<string>? options,
        bool isComboBox,
        PdfFormFieldStyle? style) {
        Guard.NotNullOrWhiteSpace(name, nameof(name));
        Guard.Positive(width, nameof(width));
        Guard.Positive(height, nameof(height));
        Guard.Positive(fontSize, nameof(fontSize));

        Kind = kind;
        Name = name;
        Width = OfficeLength.Points(width);
        Height = OfficeLength.Points(height);
        FontSize = OfficeLength.Points(fontSize);
        IsComboBox = isComboBox;
        _style = style?.Clone() ?? new PdfFormFieldStyle();

        if (kind == PdfTableCellFormFieldKind.Text) {
            Value = value ?? string.Empty;
            Options = System.Array.AsReadOnly(System.Array.Empty<string>());
            Values = System.Array.AsReadOnly(new[] { Value });
            return;
        }

        System.Collections.Generic.List<string> normalizedOptions = NormalizeOptions(options);
        string selectedValue = string.IsNullOrWhiteSpace(value) ? normalizedOptions[0] : value!;
        if (!normalizedOptions.Contains(selectedValue, System.StringComparer.Ordinal)) {
            throw new System.ArgumentException("PDF table cell choice field value must match the provided options.", nameof(value));
        }

        Value = selectedValue;
        Values = System.Array.AsReadOnly(new[] { selectedValue });
        Options = normalizedOptions.AsReadOnly();
    }

    /// <summary>Kind of AcroForm field emitted for this table cell item.</summary>
    public PdfTableCellFormFieldKind Kind { get; }

    /// <summary>Field name written to the AcroForm tree.</summary>
    public string Name { get; }

    /// <summary>Initial scalar value.</summary>
    public string Value { get; }

    /// <summary>Initial selected values. Scalar table-cell fields expose one value.</summary>
    public System.Collections.Generic.IReadOnlyList<string> Values { get; }

    /// <summary>Available choice options. Empty for text fields.</summary>
    public System.Collections.Generic.IReadOnlyList<string> Options { get; }

    /// <summary>Whether the field was created without a width.</summary>
    internal bool FillsCell { get; private set; }

    /// <summary>Preferred visual width, limited to the width of the cell. A field created without one asks for 120 points and then fills its cell.</summary>
    public OfficeLength Width { get; }

    /// <summary>Visual height.</summary>
    public OfficeLength Height { get; }

    /// <summary>Text font size.</summary>
    public OfficeLength FontSize { get; }

    /// <summary>Whether a choice field is emitted as a combo box.</summary>
    public bool IsComboBox { get; }

    /// <summary>Visual style for the generated field appearance stream.</summary>
    public PdfFormFieldStyle Style => _style.Clone();

    /// <summary>Creates a table-cell text field. Without a width, the field fills its cell.</summary>
    public static PdfTableCellFormField TextField(string name, string? value = null, OfficeLength? width = null, OfficeLength? height = null, OfficeLength? fontSize = null, PdfFormFieldStyle? style = null) =>
        new PdfTableCellFormField(PdfTableCellFormFieldKind.Text, name, (width ?? OfficeLength.Points(120)).ToPoints(), (height ?? OfficeLength.Points(18)).ToPoints(), (fontSize ?? OfficeLength.Points(10)).ToPoints(), value, null, isComboBox: false, style) { FillsCell = !width.HasValue };

    /// <summary>Creates a table-cell scalar choice field. Without a width, the field fills its cell.</summary>
    public static PdfTableCellFormField ChoiceField(string name, System.Collections.Generic.IEnumerable<string> options, string? value = null, global::OfficeIMO.OfficeLength? width = null, global::OfficeIMO.OfficeLength? height = null, global::OfficeIMO.OfficeLength? fontSize = null, bool isComboBox = true, PdfFormFieldStyle? style = null) =>
        new PdfTableCellFormField(PdfTableCellFormFieldKind.Choice, name, (width?.ToPoints() ?? 120), (height?.ToPoints() ?? 18), (fontSize?.ToPoints() ?? 10), value, options, isComboBox, style) { FillsCell = !width.HasValue };

    internal PdfTableCellFormField Clone() =>
        new PdfTableCellFormField(Kind, Name, Width.ToPoints(), Height.ToPoints(), FontSize.ToPoints(), Value, Options, IsComboBox, _style) { FillsCell = FillsCell };

    private static System.Collections.Generic.List<string> NormalizeOptions(System.Collections.Generic.IEnumerable<string>? options) {
        Guard.NotNull(options, nameof(options));

        var normalized = new System.Collections.Generic.List<string>();
        var seen = new System.Collections.Generic.HashSet<string>(System.StringComparer.Ordinal);
        foreach (string? option in options!) {
            Guard.NotNullOrWhiteSpace(option, nameof(options));
            if (!seen.Add(option!)) {
                throw new System.ArgumentException("PDF table cell choice field options must be unique.", nameof(options));
            }

            normalized.Add(option!);
        }

        if (normalized.Count == 0) {
            throw new System.ArgumentException("PDF table cell choice field requires at least one option.", nameof(options));
        }

        return normalized;
    }
}

/// <summary>Supported table-cell AcroForm field kinds.</summary>
public enum PdfTableCellFormFieldKind {
    /// <summary>Simple text field.</summary>
    Text,

    /// <summary>Scalar choice field.</summary>
    Choice
}
