using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordCharacterSpacingPhysicalLengthTests {
    [Theory]
    [InlineData(318L, 1)]
    [InlineData(-318L, -1)]
    [InlineData(0L, 0)]
    [InlineData(1363652115845L, int.MaxValue)]
    [InlineData(-1363652116480L, int.MinValue)]
    public void CharacterSpacingWritesSignedTwipsAndCanBeCleared(long emus, int expectedTwips) {
        using var document = WordDocument.Create();
        WordParagraph run = document.AddParagraph("Physical tracking");
        string initial = run.Xml().OuterXml;
        Assert.Null(run.CharacterSpacing);
        Assert.Equal(initial, run.Xml().OuterXml);
        run.CharacterSpacing(OfficeLength.Emus(emus));
        Assert.Equal(expectedTwips, run.RunXml()!.RunProperties!.Spacing!.Val!.Value);
        using var stream = new MemoryStream();
        document.Save(stream);
        stream.Position = 0;
        using var loaded = WordDocument.Load(stream);
        WordParagraph actual = loaded.Paragraphs[0];
        Assert.Equal(OfficeLength.Emus((long)expectedTwips * 635), actual.CharacterSpacing);
        actual.CharacterSpacing = null;
        Assert.Null(actual.RunXml()!.RunProperties!.GetFirstChild<Spacing>());
    }

    [Fact]
    public void OutOfRangeCharacterSpacingDoesNotChangeTheRun() {
        using var document = WordDocument.Create();
        WordParagraph run = document.AddParagraph("Keep tracking");
        run.CharacterSpacing = OfficeLength.Points(-0.5);
        string before = run.Xml().OuterXml;
        Assert.Throws<OverflowException>(() => run.CharacterSpacing = OfficeLength.Emus(((long)int.MaxValue + 1) * 635));
        Assert.Equal(before, run.Xml().OuterXml);
        Assert.Throws<OverflowException>(() => run.CharacterSpacing(OfficeLength.Emus(((long)int.MinValue - 1) * 635)));
        Assert.Equal(before, run.Xml().OuterXml);
    }
}
