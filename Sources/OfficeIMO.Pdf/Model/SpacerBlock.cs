namespace OfficeIMO.Pdf;

internal sealed class SpacerBlock : IPdfBlock {
    public double Height { get; }

    /// <summary>Whether the space ends at the bottom of the frame instead of continuing on the next one.</summary>
    public bool ClipsAtFrameEnd { get; }

    public SpacerBlock(double height, bool clipsAtFrameEnd = false) {
        Guard.NonNegative(height, nameof(height));
        Height = height;
        ClipsAtFrameEnd = clipsAtFrameEnd;
    }
}
