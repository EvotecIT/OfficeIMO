using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    private const string JoinedTextStyles =
        "<!doctype html><html lang='en-US'><style>@page{size:400px 400px;margin:20px}body,p{margin:0;font:14px/20px Arial}p{width:300px;text-align:justify}</style><section>";

    [Fact]
    public void HtmlPdf_JustifiedLineIsOneTaggedRunWithEveryWordInItsPlace() {
        string html = JoinedTextStyles + "<p>" + JustifiedText + "</p><p>End</p></section>";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, SourceOrderOptions());
        IReadOnlyList<JustifiedLine> lines = JustifiedLines(rendered);
        byte[] pdf = HtmlConversionDocument.Parse(html).ToPdf(SourceOrderOptions()).ToBytes();
        var root = SourceOrderRoot(pdf, out var elements);
        var paragraph = elements[root.ChildElementObjectNumbers[0]];

        // The last rendered line is the closing paragraph.
        Assert.Equal(lines.Count - 1, paragraph.ChildElementObjectNumbers.Count);
        Assert.Equal(JustifiedText.Replace(" ", string.Empty),
            SourceOrderOwnedText(pdf, root, elements)[0].Replace(" ", string.Empty));

        // The words of the first line, which is stretched, start where the page layout put them.
        HtmlRenderText[] words = JustificationVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderText>().ToArray();
        double[] expected = words.Where(text => text.LayoutY == words[0].LayoutY && !string.IsNullOrWhiteSpace(text.Text))
            .Select(text => text.X * 0.75D).OrderBy(x => x).ToArray();
        var spans = Assert.Single(PdfCore.PdfReadDocument.Open(pdf).Pages).GetTextSpans();
        double top = spans.Max(span => span.Y);
        double[] actual = spans.Where(span => Math.Abs(span.Y - top) < 1D && !string.IsNullOrWhiteSpace(span.Text)).Select(span => span.X).OrderBy(x => x).ToArray();
        Assert.True(expected.Length > 3, "The first line must hold several words.");
        Assert.Equal(expected.Length, actual.Length);
        for (int index = 0; index < expected.Length; index++) Assert.InRange(actual[index], expected[index] - 0.03D, expected[index] + 0.03D);
    }

    [Fact]
    public void HtmlPdf_JustifiedLineKeepsLinksAndInlineStylesApart() {
        string html = JoinedTextStyles
            + "<p>Lorem ipsum <a href='https://example.com/a'>dolor sit</a> amet <b>bold words</b> and plain ones that wrap onto another line of text</p></section>";
        byte[] pdf = HtmlConversionDocument.Parse(html).ToPdf(SourceOrderOptions()).ToBytes();
        var document = PdfCore.PdfReadDocument.Open(pdf);
        var page = Assert.Single(document.Pages);

        Assert.All(page.GetTextSpans().GroupBy(span => span.MarkedContentId), content =>
            Assert.Single(content.Where(span => !string.IsNullOrWhiteSpace(span.Text)).Select(span => span.BaseFont).Distinct()));
        Assert.Contains(PdfCore.PdfInspector.Inspect(pdf).TaggedContent!.StructureElements, item => item.StructureType == "Link");
        var words = document.ExtractText().Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal("Lorem ipsum dolor sit amet bold words and plain ones that wrap onto another line of text".Split(' '), words);
    }
}
