using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void ParagraphText_ExplicitBreakProjectionPreservesLiteralSeparatorAndSource() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.Edit(p => p.Append(CreateFlowBreakProjectionRun()));
        WordParagraph run = Assert.Single(paragraph.GetRuns());
        string sourceXml = paragraph.Xml().OuterXml;

        string projected = run.GetTextWithNonTextBreakReplacement('\n');

        Assert.Equal("\U0001F642LITERAL\u2028BEFORE\nMIDDLE\nAFTER", projected);
        Assert.Equal("\U0001F642LITERAL\u2028BEFORE\u2028MIDDLE\u2028AFTER", run.Text);
        Assert.Equal(sourceXml, paragraph.Xml().OuterXml);
    }

    [Fact]
    public void ParagraphText_VisibleXmlBreakProjectionPreservesLiteralSeparatorAndSource() {
        var paragraph = new W.Paragraph(CreateFlowBreakProjectionRun());
        string sourceXml = paragraph.OuterXml;

        string projected = WordParagraph.ReadVisibleText(OfficeXmlNode.FromSdk(paragraph), ' ');

        Assert.Equal("\U0001F642LITERAL\u2028BEFORE MIDDLE AFTER", projected);
        Assert.Equal("\U0001F642LITERAL\u2028BEFORE\u2028MIDDLE\u2028AFTER", WordParagraph.ReadVisibleText(OfficeXmlNode.FromSdk(paragraph)));
        Assert.Equal(sourceXml, paragraph.OuterXml);
    }

    private static W.Run CreateFlowBreakProjectionRun() => new(
        new W.Text("\U0001F642LITERAL\u2028BEFORE"),
        new W.Break { Type = W.BreakValues.Page },
        new W.Text("MIDDLE"),
        new W.Break { Type = W.BreakValues.Column },
        new W.Text("AFTER"));
}
