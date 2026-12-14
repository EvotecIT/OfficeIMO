namespace OfficeIMO.IWork;

/// <summary>Native table-cell padding. A declared empty padding message sets every side to zero.</summary>
public sealed class IWorkCellPadding {
    internal IWorkCellPadding(double left, double top, double right, double bottom) {
        LeftPoints = left;
        TopPoints = top;
        RightPoints = right;
        BottomPoints = bottom;
    }

    internal double LeftPoints { get; }
    /// <summary>Gets the nonnegative left inset.</summary>
    public OfficeLength Left => IWorkUnits.FromPoints(LeftPoints);
    internal double TopPoints { get; }
    /// <summary>Gets the nonnegative top inset.</summary>
    public OfficeLength Top => IWorkUnits.FromPoints(TopPoints);
    internal double RightPoints { get; }
    /// <summary>Gets the nonnegative right inset.</summary>
    public OfficeLength Right => IWorkUnits.FromPoints(RightPoints);
    internal double BottomPoints { get; }
    /// <summary>Gets the nonnegative bottom inset.</summary>
    public OfficeLength Bottom => IWorkUnits.FromPoints(BottomPoints);
}

/// <summary>The native vertical position of content within a table cell.</summary>
public enum IWorkCellVerticalAlignment {
    /// <summary>Content sits at the top of the cell.</summary>
    Top,
    /// <summary>Content is centered vertically.</summary>
    Middle,
    /// <summary>Content sits at the bottom of the cell.</summary>
    Bottom
}
