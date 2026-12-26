namespace OfficeIMO.Pdf;

internal sealed class SpacerBlock : IPdfBlock {
    public double Height { get; }

    /// <summary>Whether the space ends at the bottom of the frame instead of continuing on the next one.</summary>
    public bool ClipsAtFrameEnd { get; }

    /// <summary>Whether the space is the line of an empty paragraph rather than space between paragraphs.</summary>
    public bool IsEmptyLine { get; init; }

    /// <summary>The part of an empty paragraph's line that has to fit in the frame; the distance to the next line may pass its end.</summary>
    public double FitHeight { get; init; }

    /// <summary>Whether the space precedes a paragraph, and so disappears at the start of a page or column.</summary>
    public bool PrecedesParagraph { get; init; }

    /// <summary>Whether the space belongs to the line below it, as the spacing before a paragraph does.</summary>
    public bool LeadsLine { get; init; }

    public bool SuppressLineNumber { get; init; }

    /// <summary>Records where an empty paragraph's line lands, with the paragraph spacing below it, for the page overlay.</summary>
    public (string Name, double SpacingAfter)? LayoutAnchor { get; init; }

    public SpacerBlock(double height, bool clipsAtFrameEnd = false) {
        Guard.NonNegative(height, nameof(height));
        Height = height;
        ClipsAtFrameEnd = clipsAtFrameEnd;
    }
}
