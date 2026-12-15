using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void NativeDocCharacterScalePreservesStandardHeaderFooterStyles(bool footer, bool directReset) {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Body");
        WordParagraph paragraph = footer ? source.PageSetup.Footer.AddParagraph("Story width")
            : source.PageSetup.Header.AddParagraph("Story width");
        string styleId = footer ? "Footer" : "Header";
        paragraph.StyleId(styleId);
        WordPartXml.EditStyles(source, styles => {
            Style style = styles.Elements<Style>().Single(item => item.StyleId == styleId);
            style.StyleRunProperties ??= new StyleRunProperties();
            style.StyleRunProperties.AddChild(new CharacterScale { Val = 200L }, true);
            style.StyleRunProperties.AddChild(new Spacing { Val = 20 }, true);
        });
        if (directReset) { paragraph.CharacterScale = 100; paragraph.CharacterSpacing = OfficeLength.Emus((long)(0) * 635); }
        string SourceStyleXml() => WordPartXml.Styles(source).Elements<Style>().Single(item => item.StyleId == styleId).OuterXml;
        string before = SourceStyleXml();
        Assert.Empty(source.ValidateDocument());

        using WordDocument loaded = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        WordParagraph actual = (footer ? loaded.Sections[0].PageSetup.Footer.Paragraphs : loaded.Sections[0].PageSetup.Header.Paragraphs)
            .Single(item => item.Text == "Story width");
        Style imported = WordPartXml.Styles(loaded)
            .Elements<Style>().Single(item => item.StyleId == actual.StyleId);
        Assert.Equal(200L, imported.StyleRunProperties?.CharacterScale?.Val?.Value);
        Assert.Equal(20, imported.StyleRunProperties?.Spacing?.Val?.Value);
        Assert.Equal(directReset ? 100 : (int?)null, actual.CharacterScale);
        Assert.Equal(directReset ? OfficeLength.Zero : (OfficeLength?)null, actual.CharacterSpacing);
        Assert.Equal(before, SourceStyleXml());
        Assert.Empty(loaded.ValidateDocument());

        loaded.AddParagraph("Edited body");
        using WordDocument savedAgain = WordDocument.Load(new MemoryStream(loaded.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        WordParagraph repeated = (footer ? savedAgain.Sections[0].PageSetup.Footer.Paragraphs : savedAgain.Sections[0].PageSetup.Header.Paragraphs)
            .Single(item => item.Text == "Story width");
        Style repeatedStyle = WordPartXml.Styles(savedAgain)
            .Elements<Style>().Single(item => item.StyleId == repeated.StyleId);
        Assert.Equal(200L, repeatedStyle.StyleRunProperties?.CharacterScale?.Val?.Value);
        Assert.Equal(20, repeatedStyle.StyleRunProperties?.Spacing?.Val?.Value);
        Assert.Equal(directReset ? 100 : (int?)null, repeated.CharacterScale);
        Assert.Equal(directReset ? OfficeLength.Zero : (OfficeLength?)null, repeated.CharacterSpacing);
        Assert.Contains(savedAgain.Paragraphs, item => item.Text == "Edited body");
        Assert.Empty(savedAgain.ValidateDocument());
    }
}
