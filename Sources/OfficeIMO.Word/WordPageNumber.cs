namespace OfficeIMO.Word;

/// <summary>
/// Inserts and controls page-number elements.
/// </summary>
[PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
public sealed partial class WordPageNumber {
    private readonly WordParagraph _wordParagraph;
    private readonly List<WordParagraph> _listParagraphs;

    /// <summary>
    /// Gets or sets the alignment of the page-number paragraph.
    /// </summary>
    public WordParagraphAlignment? ParagraphAlignment {
        get {
            return this._wordParagraph.ParagraphAlignment;
        }
        set {
            this._wordParagraph.ParagraphAlignment = value;
        }
    }

    /// <summary>
    /// Gets the primary paragraph containing the page number field.
    /// </summary>
    public WordParagraph Paragraph { get { return _wordParagraph; } }

    /// <summary>
    /// Gets all paragraphs that make up the page number content.
    /// </summary>
    public IReadOnlyList<WordParagraph> Paragraphs { get { return _listParagraphs; } }

    /// <summary>
    /// Gets the underlying field representing the page number.
    /// </summary>
    public WordField? Field { get { return _wordParagraph.Field; } }

    /// <summary>
    /// Gets the numeric value from the field text if available.
    /// </summary>
    public int? Number {
        get {
            var pageField = Field;
            return pageField != null && int.TryParse(pageField.Text, out int result) ? result : null;
        }
    }
}
