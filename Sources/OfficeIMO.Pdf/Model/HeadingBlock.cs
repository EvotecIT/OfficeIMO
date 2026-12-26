namespace OfficeIMO.Pdf;

internal sealed class HeadingBlock : IPdfBlock {
    public int Level { get; }
    public string Text { get; }
    public OfficeAlignment Alignment { get; }
    public global::OfficeIMO.OfficeColor? Color { get; }
    public string? LinkUri { get; }
    public string? LinkDestinationName { get; }
    public string? LinkContents { get; }
    public PdfHeadingStyle? Style { get; }
    public System.Collections.Generic.IReadOnlyList<PdfTextRun>? Runs { get; }
    internal bool IsRightToLeft { get; set; }
    /// <summary>Document titles sit above the heading hierarchy and stay out of the generated outline.</summary>
    internal bool IsTitle { get; set; }
    public HeadingBlock(int level, string text, OfficeAlignment alignment, global::OfficeIMO.OfficeColor? color, string? linkUri = null, PdfHeadingStyle? style = null, string? linkContents = null, string? linkDestinationName = null, System.Collections.Generic.IReadOnlyList<PdfTextRun>? runs = null) {
        if (level < 1 || level > 9) throw new System.ArgumentOutOfRangeException(nameof(level), level, "Heading level must be between 1 and 9.");
        Guard.NotNullOrWhiteSpace(text, nameof(text));
        if (alignment != OfficeAlignment.Justify || style?.UseWordJustificationSpacing != true)
            alignment = Guard.LeftCenterRightAlign(alignment, nameof(alignment), "Heading");
        if (linkUri != null && linkDestinationName != null) {
            throw new System.ArgumentException("A heading link can target either a URI or a bookmark, not both.", nameof(linkDestinationName));
        }

        bool hasLinkTarget = linkUri != null || linkDestinationName != null;
        if (linkContents != null && !hasLinkTarget) {
            throw new System.ArgumentException("Heading link annotation contents require a link target.", nameof(linkContents));
        }

        if (linkUri != null) {
            Guard.UriAction(linkUri, nameof(linkUri));
        }

        if (linkDestinationName != null) {
            Guard.NotNullOrWhiteSpace(linkDestinationName, nameof(linkDestinationName));
        }

        if (hasLinkTarget && linkContents != null) {
            Guard.NotNullOrWhiteSpace(linkContents, nameof(linkContents));
        }

        Level = level; Text = text; Alignment = alignment; Color = color; LinkUri = linkUri; LinkDestinationName = linkDestinationName; LinkContents = hasLinkTarget ? linkContents ?? text : null; Style = style?.Clone();
        Runs = runs == null ? null : new System.Collections.Generic.List<PdfTextRun>(runs).AsReadOnly();
    }
}
