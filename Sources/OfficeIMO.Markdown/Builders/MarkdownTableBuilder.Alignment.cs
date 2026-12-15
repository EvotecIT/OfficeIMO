namespace OfficeIMO.Markdown;

public sealed partial class MarkdownTableBuilder {
    internal static OfficeAlignment? ToMarkdownAlignment(OfficeAlignment? alignment) => alignment switch {
        null => null,
        OfficeAlignment.Left or OfficeAlignment.Start => OfficeAlignment.Left,
        OfficeAlignment.Center => OfficeAlignment.Center,
        OfficeAlignment.Right or OfficeAlignment.End => OfficeAlignment.Right,
        _ => throw new ArgumentOutOfRangeException(nameof(alignment), "Markdown pipe tables support left, center and right alignment.")
    };
}
