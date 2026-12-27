namespace OfficeIMO.Pdf;

/// <summary>Form field placed in document flow.</summary>
internal abstract class FormFieldBlock : IPdfBlock {
    protected FormFieldBlock(string displayName, string name, double? width, double height, OfficeAlignment alignment,
        double spacingBefore, double spacingAfter, PdfFormFieldStyle? style) {
        Guard.NotNullOrWhiteSpace(name, nameof(name));
        if (width.HasValue) Guard.Positive(width.Value, nameof(width));
        Guard.Positive(height, nameof(height));
        Guard.NonNegative(spacingBefore, nameof(spacingBefore));
        Guard.NonNegative(spacingAfter, nameof(spacingAfter));
        DisplayName = displayName;
        Name = name;
        Width = width;
        Height = height;
        Alignment = Guard.LeftCenterRightAlign(alignment, nameof(alignment), displayName);
        SpacingBefore = spacingBefore;
        SpacingAfter = spacingAfter;
        Style = style?.Clone() ?? new PdfFormFieldStyle();
    }

    /// <summary>What messages call this kind of field.</summary>
    public string DisplayName { get; }
    public string Name { get; }
    /// <summary>Width in points, or null for a field as wide as the column or page content around it.</summary>
    public double? Width { get; }
    public virtual double Height { get; }
    public OfficeAlignment Alignment { get; }
    public double SpacingBefore { get; }
    public double SpacingAfter { get; }
    public PdfFormFieldStyle Style { get; }
}
