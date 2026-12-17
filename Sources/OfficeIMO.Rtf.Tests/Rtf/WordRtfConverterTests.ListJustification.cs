using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public partial class WordRtfConverterTests {
    [Theory]
    [InlineData("start", OfficeHorizontalAlignment.Left)]
    [InlineData("end", OfficeHorizontalAlignment.Right)]
    [InlineData("center", OfficeHorizontalAlignment.Center)]
    [InlineData("both", OfficeHorizontalAlignment.Left)]
    public void WordToRtfAcceptsWordListJustificationTokens(string token, OfficeHorizontalAlignment expected) {
        using WordDocument word = WordDocument.Create();
        WordList list = word.AddList(WordListStyle.Bulleted);
        list.AddItem("An aligned list item");
        WordPartXml.EditNumbering(word, numbering => {
            foreach (LevelJustification justification in numbering.Descendants<LevelJustification>()) {
                justification.SetAttribute(new OpenXmlAttribute("w", "val",
                    "http://schemas.openxmlformats.org/wordprocessingml/2006/main", token));
            }
        });

        RtfDocument converted = RtfDocument.Parse(word.ToRtf().ToRtf());

        Assert.NotEmpty(converted.ListDefinitions);
        Assert.All(converted.ListDefinitions.SelectMany(definition => definition.Levels),
            level => Assert.Equal(expected, level.Alignment));
        Assert.Contains(converted.Paragraphs, paragraph => paragraph.ToPlainText().Contains("An aligned list item"));
    }
}
