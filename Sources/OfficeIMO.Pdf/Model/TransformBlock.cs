namespace OfficeIMO.Pdf;

/// <summary>Places flow content as one rotated or scaled object that is never split between pages.</summary>
internal sealed class TransformBlock : IPdfBlock {
    public TransformBlock(IEnumerable<IPdfBlock> blocks, double rotation, double scale, double? minimumFitScale, PdfPanelStyle outer) {
        Blocks = blocks.ToArray();
        Rotation = rotation;
        Scale = scale;
        MinimumFitScale = minimumFitScale;
        MaxWidth = outer.MaxWidth?.ToPoints();
        Alignment = outer.Alignment;
        SpacingBefore = outer.SpacingBefore.ToPoints();
        SpacingAfter = outer.SpacingAfter.ToPoints();
        KeepWithNext = outer.KeepWithNext;
    }

    public IReadOnlyList<IPdfBlock> Blocks { get; }
    /// <summary>Clockwise rotation in degrees, from 0 up to 360.</summary>
    public double Rotation { get; }
    public double Scale { get; }
    /// <summary>The smallest additional scale allowed when the content shrinks to the available space.</summary>
    public double? MinimumFitScale { get; }
    /// <summary>Width of the content before it is transformed.</summary>
    public double? MaxWidth { get; }
    public OfficeAlignment Alignment { get; }
    public double SpacingBefore { get; }
    public double SpacingAfter { get; }
    public bool KeepWithNext { get; }
}
