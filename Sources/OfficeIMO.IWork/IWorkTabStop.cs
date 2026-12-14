namespace OfficeIMO.IWork;

/// <summary>Alignment of text at a recovered custom tab stop.</summary>
public enum IWorkTabAlignment {
    /// <summary>Aligns the left edge.</summary>
    Left,
    /// <summary>Centers text.</summary>
    Center,
    /// <summary>Aligns the right edge.</summary>
    Right,
    /// <summary>Aligns the decimal separator.</summary>
    Decimal
}

/// <summary>A qualified explicit tab stop without a leader.</summary>
public sealed class IWorkTabStop {
    internal IWorkTabStop(double positionPoints, IWorkTabAlignment alignment) {
        PositionPoints = positionPoints;
        Alignment = alignment;
    }

    /// <summary>Creates a finite nonnegative native tab stop without a leader, using native float precision.</summary>
    public static IWorkTabStop Create(OfficeLength position, IWorkTabAlignment alignment = IWorkTabAlignment.Left) {
        IWorkCreationValidation.ValidateFinite(IWorkUnits.ToPoints(position), nameof(position));
        if (IWorkUnits.ToPoints(position) < 0) throw new ArgumentOutOfRangeException(nameof(position));
        if ((uint)alignment > (uint)IWorkTabAlignment.Decimal) throw new ArgumentOutOfRangeException(nameof(alignment));
        return new IWorkTabStop(IWorkUnits.ToPoints(position) == 0 ? 0 : IWorkUnits.ToPoints(position), alignment);
    }
    internal double PositionPoints { get; }
    /// <summary>Gets the source position.</summary>
    public OfficeLength Position => IWorkUnits.FromPoints(PositionPoints);
    /// <summary>Gets the text alignment.</summary>
    public IWorkTabAlignment Alignment { get; }
}
