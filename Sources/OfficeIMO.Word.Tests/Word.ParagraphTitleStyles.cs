using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(WordParagraphStyle.Title, "Title")]
    [InlineData(WordParagraphStyle.Subtitle, "Subtitle")]
    public void BuiltInTitleStylesCanBeSelectedAndReadBackThroughTheTypedApi(WordParagraphStyle style, string styleId) {
        using var document = WordDocument.Create();
        document.AddParagraph("Quarterly results").Style = style;
        Assert.Equal(styleId, document.Styles.GetOrAdd(style).StyleId);
        using var saved = WordDocument.Load(new System.IO.MemoryStream(document.ToBytes()));
        var paragraph = Assert.Single(saved.Paragraphs);
        Assert.Equal(style, paragraph.Style);
        Assert.Empty(saved.ValidateDocument());
    }
}
