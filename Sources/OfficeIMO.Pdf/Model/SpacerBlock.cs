namespace OfficeIMO.Pdf;

internal sealed class SpacerBlock : IPdfBlock {
    public double Height { get; }

    /// <summary>Whether the space ends at the bottom of the frame instead of continuing on the next one.</summary>
    public bool ClipsAtFrameEnd { get; }

    /// <summary>Whether the space is the line of an empty paragraph rather than space between paragraphs.</summary>
    public bool IsEmptyLine { get; init; }

    public bool SuppressLineNumber { get; init; }

    /// <summary>The part of an empty line that must fit on its page; line spacing below the mark can run past the end.</summary>
    public double? FrameFitHeight { get; init; }

    public SpacerBlock ClippedAtFrameEnd() => new(Height, clipsAtFrameEnd: true) { IsEmptyLine = IsEmptyLine, SuppressLineNumber = SuppressLineNumber };

    public SpacerBlock(double height, bool clipsAtFrameEnd = false) {
        Guard.NonNegative(height, nameof(height));
        Height = height;
        ClipsAtFrameEnd = clipsAtFrameEnd;
    }
}
