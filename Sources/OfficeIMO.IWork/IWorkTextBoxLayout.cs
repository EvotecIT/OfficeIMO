namespace OfficeIMO.IWork;

/// <summary>Selected text-frame formatting, including inherited padding and alignment.</summary>
public sealed class IWorkTextBoxLayout {
    internal IWorkTextBoxLayout(bool? shrinkToFit, OfficeTextVerticalAlignment? verticalAlignment,
        double? left, double? top, double? right, double? bottom, bool singleColumn = false) {
        ShrinkToFit = shrinkToFit;
        VerticalAlignment = verticalAlignment;
        LeftInsetPoints = left;
        TopInsetPoints = top;
        RightInsetPoints = right;
        BottomInsetPoints = bottom;
        SupportsFixedFramePagination = singleColumn && shrinkToFit.HasValue && verticalAlignment.HasValue
            && left.HasValue && top.HasValue && right.HasValue && bottom.HasValue;
    }

    internal bool SupportsFixedFramePagination { get; }

    /// <summary>Gets whether text scales down to fit its fixed frame; null means unspecified.</summary>
    public bool? ShrinkToFit { get; }
    /// <summary>Gets the selected vertical alignment.</summary>
    public OfficeTextVerticalAlignment? VerticalAlignment { get; }
    internal double? LeftInsetPoints { get; }
    /// <summary>Gets left text padding.</summary>
    public OfficeLength? LeftInset => IWorkUnits.FromPoints(LeftInsetPoints);
    internal double? TopInsetPoints { get; }
    /// <summary>Gets top text padding.</summary>
    public OfficeLength? TopInset => IWorkUnits.FromPoints(TopInsetPoints);
    internal double? RightInsetPoints { get; }
    /// <summary>Gets right text padding.</summary>
    public OfficeLength? RightInset => IWorkUnits.FromPoints(RightInsetPoints);
    internal double? BottomInsetPoints { get; }
    /// <summary>Gets bottom text padding.</summary>
    public OfficeLength? BottomInset => IWorkUnits.FromPoints(BottomInsetPoints);
}
