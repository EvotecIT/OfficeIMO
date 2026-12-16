namespace OfficeIMO.Word;

public partial class WordList {
    /// <summary>Adds a task item containing an editable checkbox and text.</summary>
    [PowerForge.Fluent.FluentScope]
    public WordParagraph AddTaskItem(string text, bool done = false, int level = 0) {
        ArgumentNullException.ThrowIfNull(text);
        var paragraph = AddItem(string.Empty, level);
        paragraph.AddCheckBox(done);
        if (text.Length > 0) paragraph.AddText(" " + text);
        return paragraph;
    }

    /// <summary>Adds an item whose text links to the supplied destination.</summary>
    [PowerForge.Fluent.FluentScope]
    public WordParagraph AddLinkItem(string text, Uri destination, int level = 0, WordHyperlinkOptions? options = null) {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(destination);
        var paragraph = AddItem(string.Empty, level);
        paragraph.AddHyperlink(text, destination, options);
        return paragraph;
    }
}
