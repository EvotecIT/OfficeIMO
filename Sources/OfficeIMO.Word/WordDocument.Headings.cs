namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Adds a heading paragraph using the document's built-in heading style.</summary>
    /// <param name="text">Heading text.</param>
    /// <param name="level">Heading level from one through nine.</param>
    /// <returns>The created heading paragraph.</returns>
    [PowerForge.Fluent.FluentScope]
    public WordParagraph AddHeading(string text, int level = 1) {
        ArgumentNullException.ThrowIfNull(text);
        WordParagraphStyle style = level switch {
            1 => WordParagraphStyle.Heading1,
            2 => WordParagraphStyle.Heading2,
            3 => WordParagraphStyle.Heading3,
            4 => WordParagraphStyle.Heading4,
            5 => WordParagraphStyle.Heading5,
            6 => WordParagraphStyle.Heading6,
            7 => WordParagraphStyle.Heading7,
            8 => WordParagraphStyle.Heading8,
            9 => WordParagraphStyle.Heading9,
            _ => throw new ArgumentOutOfRangeException(nameof(level), "Heading levels range from one through nine.")
        };
        return AddParagraph(text).SetStyle(style);
    }
}
