using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Epub;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;

namespace OfficeIMO.Workflows.Tests;

public sealed class PdfEpubTextCleanupTests {
    private static readonly XNamespace Ops = "http://www.idpf.org/2007/ops";

    [Fact]
    public async Task FootnoteWithoutBodyReferenceIsNotLinkedToItsOwnMarker() {
        byte[] pdf = Page(canvas => {
            Text(canvas, "The crew kept a careful log of the soundings.", 131);
            Text(canvas, "1 See the harbor log¹ for details.", 601, 8);
        });

        XDocument chapter = await ConvertSingleChapterAsync(pdf);

        Assert.DoesNotContain(chapter.Descendants(), element => (string?)element.Attribute(Ops + "type") == "noteref");
    }

    [Fact]
    public async Task FootnoteReferenceInsideATableCellIsLinked() {
        using PdfDocument document = NewDocument();
        document.Paragraph(p => p.AddText("Survey values follow."))
            .Paragraph(p => p.AddText("Depths were sounded at dawn from the north station."))
            .Table(new[] {
                new[] { "Station", "Depth" },
                new[] { "North¹", "12" }
            })
            .Canvas(canvas => Text(canvas, "1 Measured at low tide.", 601, 8));

        XDocument chapter = await ConvertSingleChapterAsync(document.ToBytes());

        XElement reference = Assert.Single(chapter.Descendants(), element => (string?)element.Attribute(Ops + "type") == "noteref");
        Assert.Equal("td", reference.Parent!.Name.LocalName);
        XElement note = Assert.Single(chapter.Descendants(), element => (string?)element.Attribute(Ops + "type") == "footnote");
        Assert.Equal("#" + (string?)note.Attribute("id"), (string?)reference.Attribute("href"));
    }

    [Fact]
    public void ReadingFlowAddsNoWayBackFromAFootnote() {
        using PdfDocument document = NewDocument();
        document.Paragraph(p => p.AddText("The crew logged the depths¹ at dawn."))
            .Canvas(canvas => Text(canvas, "1 Measured at low tide.", 601, 8));

        IReadOnlyList<PdfReadingBlock> blocks = PdfEpubConversion.ReadFlow(PdfDocument.Load(document.ToBytes()), (_, _) => null, default);

        PdfReadingBlock note = Assert.Single(blocks, block => block.Kind == PdfReadingBlock.Footnote);
        Assert.EndsWith("Measured at low tide.", string.Concat(note.Text!.Select(run => run.Text)).TrimEnd());
    }

    [Fact]
    public void ReadingFlowSaysWhichPageHasAPictureItLeftOut() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(40, 40, OfficeColor.Red));
        byte[] upright = Page(canvas => {
            Text(canvas, "The harbour at dawn.", 74);
            canvas.Image(png, Pt(46), Pt(131), Pt(40), Pt(40));
        });
        byte[] turned = PdfPageEditor.RotatePages(upright, 90, 1);

        IReadOnlyList<PdfReadingBlock> shown = PdfEpubConversion.ReadFlow(PdfDocument.Load(upright), (_, _) => "harbour.png", default);
        IReadOnlyList<PdfReadingBlock> left = PdfEpubConversion.ReadFlow(PdfDocument.Load(turned), (_, _) => "harbour.png", default);

        Assert.Contains(shown, block => block.Kind == PdfReadingBlock.Picture);
        Assert.DoesNotContain(shown, block => block.Kind == PdfReadingBlock.MissingPicture);
        Assert.Equal(1, Assert.Single(left, block => block.Kind == PdfReadingBlock.MissingPicture).Page);
    }

    [Theory]
    [InlineData("(c)", "(d)", "c.", "d.")]
    [InlineData("(B)", "(C)", "B.", "C.")]
    [InlineData("4.", "5.", "4.", "5.")]
    public void ReadingFlowKeepsTheNumberingOfAList(string first, string second, string firstShown, string secondShown) {
        using PdfDocument document = PdfDocument.Create();
        document.AddParagraph("The crew follows these steps at every station.");
        document.AddList(new[] { new PdfListItem("Lower the line", marker: first), new PdfListItem("Read the mark", marker: second) });

        IReadOnlyList<PdfReadingBlock> blocks = PdfEpubConversion.ReadFlow(PdfDocument.Load(document.ToBytes()), (_, _) => null, default);

        Assert.Equal([firstShown, secondShown], blocks.Where(block => block.Kind == PdfReadingBlock.ListItem).Select(block => block.Marker));
    }

    [Fact]
    public async Task LineBreakJoinDoesNotEditAnotherParagraphWithTheSameText() {
        byte[] pdf = Page(canvas => {
            Text(canvas, "An international crew joined the survey.", 74);
            canvas.Text("Use", Pt(46), Pt(131), Pt(40), Pt(28), Pt(12), font: PdfStandardFont.HelveticaBold);
            canvas.Text("inter-", Pt(72), Pt(131), Pt(200), Pt(28), Pt(12), font: PdfStandardFont.Helvetica);
            Text(canvas, "national trade", 146);
            Text(canvas, "Use inter- national trade", 230);
        });

        XDocument chapter = await ConvertSingleChapterAsync(pdf);

        Assert.Contains(chapter.Descendants(), element => element.Name.LocalName == "p" &&
            element.Value.Trim() == "Use inter- national trade" && !element.Elements().Any());
    }

    [Fact]
    public async Task WordJoinedAcrossPagesKeepsItsPunctuation() {
        using PdfDocument document = NewDocument();
        document.Content.Canvas(canvas => {
            Text(canvas, "An international crew joined the survey.", 74);
            Text(canvas, "The log of the conversion ends with this inter-", 597);
        }).PageBreak().Canvas(canvas => {
            Text(canvas, "national, but the survey continued past the harbor.", 84);
        });

        string text = string.Join(" ", (await ConvertAsync(document.ToBytes())).Chapters.Select(chapter => chapter.Text));

        Assert.Contains("ends with this international,", text, StringComparison.Ordinal);
        Assert.Contains("but the survey continued", text, StringComparison.Ordinal);
        Assert.DoesNotContain(" ,", text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task PageTargetPrecedesTheTextOfAChapterOpeningBlock() {
        EpubDocument book = await ConvertAsync(PdfEpubFixture.WithoutBookmarks());

        EpubNavigationItem page = Assert.Single(book.PageList, item => item.Label == "Page 3");
        EpubChapter chapter = Assert.Single(book.Chapters, item => item.Path == page.Target);
        XDocument html = XDocument.Parse(Assert.IsType<string>(chapter.Html));
        XElement target = Assert.Single(html.Descendants(), element => (string?)element.Attribute("id") == page.Fragment);
        if (target.Parent!.Name.LocalName != "body")
            Assert.Same(target, target.Parent.Nodes().First());
        Assert.Contains("Chapter II: Soundings", target.Parent.Value, StringComparison.Ordinal);
    }

    private static async Task<XDocument> ConvertSingleChapterAsync(byte[] pdf) {
        EpubDocument book = await ConvertAsync(pdf);
        return XDocument.Parse(Assert.IsType<string>(Assert.Single(book.Chapters).Html));
    }

    private static async Task<EpubDocument> ConvertAsync(byte[] pdf) {
        DirectoryInfo directory = Directory.CreateTempSubdirectory("officeimo-pdf-epub-cleanup-");
        try {
            string input = Path.Combine(directory.FullName, "manual.pdf");
            string output = Path.Combine(directory.FullName, "book.epub");
            File.WriteAllBytes(input, pdf);
            OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert,
                ConversionRouteId = "pdf-epub",
                InputPath = input,
                OutputPath = output,
                ConversionOptions = new OfficeConversionOptions {
                    RouteOptions = new OfficeWorkflowRouteOptions { PdfEpub = new PdfEpubOptions { Layout = PdfEpubLayout.Reflowable } }
                }
            });
            Assert.True(result.Succeeded, result.Summary);
            return EpubDocument.Load(output, new EpubLoadOptions { IncludeRawHtml = true, FallbackToHtmlScan = false });
        } finally {
            directory.Delete(recursive: true);
        }
    }

    private static byte[] Page(Action<PdfPageCanvas> draw) {
        using PdfDocument document = NewDocument();
        document.Content.Canvas(draw);
        return document.ToBytes();
    }

    private static PdfDocument NewDocument() {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = { Size = new OfficePageSize(Pt(540), Pt(720)) },
            CreateOutlineFromHeadings = false,
            DefaultFont = PdfStandardFont.Helvetica
        });
        document.UpdateProperties(new PdfDocumentProperties { Title = "Survey notes" });
        return document;
    }

    private static void Text(PdfPageCanvas canvas, string text, int top, int size = 12) =>
        canvas.Text(text, Pt(46), Pt(top), Pt(470), Pt(28), Pt(size), font: PdfStandardFont.Helvetica);

    private static OfficeLength Pt(int value) => OfficeLength.Points(value);
}
