using OfficeIMO.Word;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void NumberedRunningStoryAdmissionPreservesMixedContentInOtherActiveVariants(bool footer, bool even) {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordList list = document.AddList(WordListStyle.Numbered);
        WordParagraph template = list.AddItem("TEMPLATE");
        WordSection section = document.Sections[0];
        section.PageSetup.DifferentFirstPage = !even;
        section.PageSetup.DifferentOddAndEvenPages = even;
        WordHeaderFooter normal = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        WordHeaderFooter mixed = footer
            ? even ? document.PageSetup.EvenPageFooter : document.PageSetup.FirstPageFooter
            : even ? document.PageSetup.EvenPageHeader : document.PageSetup.FirstPageHeader;
        W.ParagraphProperties templateProperties = template.Xml().ParagraphProperties!;
        normal.AddParagraph("PLAIN-LIST").Edit(p => p.ParagraphProperties = (W.ParagraphProperties)templateProperties.CloneNode(true));
        WordParagraph outer = mixed.AddParagraph("PREFIX");
        WordParagraph box = outer.AddTextBox("BOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square }).Paragraphs.Single();
        box.Edit(p => {
            p.ParagraphProperties = (W.ParagraphProperties)templateProperties.CloneNode(true);
            p.Descendants<W.Break>().ToList().ForEach(item => item.Remove());
        });
        outer.Edit(p => p.Append(new W.SimpleField(new W.Run(new W.Text("999"))) { Instruction = " PAGE " }));
        outer.AddText("SUFFIX");
        WordPartXml.EditBody(document, body => body.Elements<W.Paragraph>().Single(p => p.InnerText == "TEMPLATE").Remove());
        document.AddParagraph("BODY"); document.AddParagraph().AddBreak(WordBreakType.Page); document.AddParagraph("BODY");
        Assert.Empty(document.ValidateDocument());
        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Equal(2, pdf.NumberOfPages);
        string text = pdf.GetPage(even ? 2 : 1).Text;
        Assert.Contains("PREFIX", text); Assert.Contains("BOX", text); Assert.Contains("SUFFIX", text);
        Assert.DoesNotContain("999", text);
        Assert.Contains("PLAIN-LIST", pdf.GetPage(even ? 1 : 2).Text);
    }
}
