namespace OfficeIMO.IWork;

/// <summary>A supported native table-cell or default fill, including an explicit no-fill override.</summary>
public sealed class IWorkCellFill {
    internal IWorkCellFill(OfficeColor? color) => Color = color;

    /// <summary>Gets the opaque source color. Null represents an explicit no-fill declaration.</summary>
    public OfficeColor? Color { get; }

    /// <summary>Gets whether the fill explicitly clears an inherited fill.</summary>
    public bool IsNone => Color == null;
}
