using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public sealed class RtfWordPropertyFieldTests {
    [Fact]
    public void ToRtf_BeforeTheFirstSaveShowsThePropertyValue() {
        using WordDocument document = WordDocument.Create();
        document.Properties.Title = "Quarterly";
        document.AddParagraph().AddField(WordFieldType.Title);

        using WordDocument converted = document.ToRtf().ToWord();

        Assert.Equal("Quarterly", Assert.Single(converted.Fields).Text);
        Assert.Equal("[Document Title]", Assert.Single(document.Fields).Text);
    }
}
