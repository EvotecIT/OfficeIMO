using OfficeIMO.Word;
using W = DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Content and formatting of single runs.
public sealed partial class WordPdfWordLayoutTests {
    private const string PlainArial = "<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/>";

    // A header with a page number is written in one piece, which used to leave these characters out.
    [Fact]
    public void SaveAsPdf_HeaderWithAPageNumberKeepsSymbolsHyphensAndLineEnds() {
        string Run(string content) => $"<w:r><w:rPr>{PlainArial}<w:sz w:val=\"24\"/></w:rPr>{content}</w:r>";
        using PdfPigDocument pdf = Render("<w:p><w:r><w:t>BODY</w:t></w:r></w:p>", header: "<w:p>" + Run("<w:t>A</w:t><w:noBreakHyphen/><w:t>B</w:t>") +
            Run("<w:sym w:font=\"Arial\" w:char=\"00A9\"/>") + Run("<w:t>C</w:t><w:cr/><w:t>D</w:t>") + Run("<w:fldChar w:fldCharType=\"begin\"/>") +
            Run("<w:instrText> PAGE </w:instrText>") + Run("<w:fldChar w:fldCharType=\"separate\"/>") + Run("<w:t>7</w:t>") + Run("<w:fldChar w:fldCharType=\"end\"/>") + "</w:p>");
        var header = pdf.GetPage(1).Letters.Take(7).ToArray();
        Assert.Equal("AB\u00A9CD1", string.Concat(header.Select(letter => letter.Value)).Replace("\u2010", "").Replace("\u2011", "").Replace("-", ""));
        Assert.All(header.Take(5), letter => Assert.Equal(header[0].StartBaseLine.Y, letter.StartBaseLine.Y, 2));
        Assert.Equal(header[0].StartBaseLine.X, header[5].StartBaseLine.X, 1);
        Assert.True(header[5].StartBaseLine.Y < header[0].StartBaseLine.Y - 10D);
    }

    // The line of a shadowed run reaches as far as its shadow, in the body and in a header.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_TextShadowMakesItsLineTaller(bool inHeader) {
        const string shadow = "<w14:shadow xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" w14:blurRad=\"50800\" w14:dist=\"0\" w14:dir=\"0\" w14:sx=\"100000\" w14:sy=\"100000\" " +
            "w14:kx=\"0\" w14:ky=\"0\" w14:algn=\"tl\"><w14:srgbClr w14:val=\"000000\"/></w14:shadow>";
        string Row(string text, string effect) => "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>" +
            $"<w:r><w:rPr>{PlainArial}<w:sz w:val=\"24\"/>{effect}</w:rPr><w:t>{text}</w:t></w:r></w:p>";
        double[] Steps(string effect) {
            string rows = Row("ONE", string.Empty) + Row("TWO", effect) + Row("THREE", string.Empty);
            using PdfPigDocument pdf = inHeader ? Render("<w:p/>", header: rows) : Render(rows);
            return new[] { Baseline(pdf, "ONE") - Baseline(pdf, "TWO"), Baseline(pdf, "TWO") - Baseline(pdf, "THREE") };
        }
        double[] plain = Steps(string.Empty), shadowed = Steps(shadow);
        // Word adds 1.1 points above and 1.2 below at this size for a blur of 4 points.
        Assert.Equal(1.1D, shadowed[0] - plain[0], 0.15D);
        Assert.Equal(1.2D, shadowed[1] - plain[1], 0.15D);
    }

    // A quotation mark typed in a right-to-left run takes the complex-script font, which its style can set.
    [Fact]
    public void SaveAsPdf_RightToLeftRunTakesTheComplexScriptFontOfItsStyle() {
        using PdfPigDocument pdf = Render("<w:p><w:pPr><w:pStyle w:val=\"Quoted\"/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>\u201C</w:t></w:r></w:p>",
            styles: "<w:style w:type=\"paragraph\" w:styleId=\"Quoted\"><w:name w:val=\"Quoted\"/><w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\" w:cs=\"Arial\"/></w:rPr></w:style>");
        Assert.Matches("Arial|LiberationSans", Assert.Single(pdf.GetPage(1).Letters).FontName);
    }

    // Some programs write the properties of a run in several elements; Word applies all of them.
    [Fact]
    public void SaveAsPdf_RunWithSeveralPropertyElementsTakesAllOfThem() {
        using PdfPigDocument pdf = Render($"<w:p><w:r><w:rPr>{PlainArial}<w:sz w:val=\"20\"/></w:rPr><w:rPr><w:b/><w:sz w:val=\"40\"/></w:rPr><w:t>X</w:t></w:r></w:p>");
        var letter = Assert.Single(pdf.GetPage(1).Letters);
        Assert.Equal(20D, letter.PointSize, 1);
        Assert.Contains("Bold", letter.FontName, StringComparison.Ordinal);
    }

    [Fact]
    public void EditingARunWithSeveralPropertyElementsJoinsThemInOrder() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("X");
        paragraph.EditRun(run => {
            run.RunProperties = new W.RunProperties(new W.FontSize { Val = "20" });
            run.InsertAfter(new W.RunProperties(new W.Bold(), new W.FontSize { Val = "40" }), run.RunProperties);
        });
        Assert.True(paragraph.Bold);

        paragraph.Italic = true;

        paragraph.EditRun(run => {
            W.RunProperties properties = Assert.Single(run.Elements<W.RunProperties>());
            Assert.Equal(new[] { "b", "i", "sz" }, properties.ChildElements.Select(child => child.LocalName).Where(name => name is "b" or "i" or "sz"));
            Assert.Equal("40", properties.FontSize!.Val!.Value);
        });
    }

    // Justification narrows the spaces between words, but not those before the first word of a line.
    [Theory]
    [InlineData("", 6558, true)]
    [InlineData("mm", 6225, false)]
    public void SaveAsPdf_SpacesBeforeTheFirstWordKeepTheirWidth(string before, int rightIndent, bool wraps) {
        // The text is three points wider than its line.
        using PdfPigDocument pdf = Render($"<w:p><w:pPr><w:ind w:right=\"{rightIndent}\"/><w:jc w:val=\"both\"/></w:pPr><w:r><w:rPr>{PlainArial}<w:sz w:val=\"20\"/></w:rPr>" +
            $"<w:t xml:space=\"preserve\">{before}{new string(' ', 60)}WORD</w:t></w:r></w:p>");
        double left = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "WORD").Letters[0].StartBaseLine.X;
        if (wraps) Assert.Equal(Margin, left, 1);
        else Assert.InRange(left, Margin + 150D, Margin + 200D);
    }

    [Fact]
    public void ReadingARunWithSeveralPropertyElementsLeavesTheDocumentAlone() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("X");
        paragraph.EditRun(run => {
            run.RunProperties = new W.RunProperties(new W.Bold());
            run.InsertAfter(new W.RunProperties(new W.Italic()), run.RunProperties);
        });
        Assert.True(paragraph.Bold);
        int nodes = paragraph.ParagraphNode.Tree!.NodeCount;

        Assert.True(paragraph.Bold && paragraph.Italic);

        Assert.Equal(nodes, paragraph.ParagraphNode.Tree!.NodeCount);
    }

    // The stored result of a drop-down field can be a hyphen, a tab or a picture instead of text. An empty or hidden one is filled in.
    [Theory]
    [InlineData("<w:noBreakHyphen/>", false)]
    [InlineData("<w:tab/>", false)]
    [InlineData("<w:t></w:t>", true)]
    [InlineData("<w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t75\" style=\"width:20pt;height:20pt\"><v:imagedata r:id=\"{image}\"/></v:shape></w:pict>", false)]
    [InlineData("<w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t75\" style=\"position:absolute;width:20pt;height:20pt;flip:x\"><v:imagedata r:id=\"{image}\"/></v:shape></w:pict>", false)]
    [InlineData("<w:rPr><w:vanish/></w:rPr><w:tab/>", true)]
    [InlineData("<w:rPr><w:vanish/></w:rPr><w:t>STORED</w:t>", true)]
    public void SaveAsPdf_DropDownWithAStoredControlIsNotFilledIn(string result, bool filled) {
        using PdfPigDocument pdf = Render("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:enabled/><w:ddList><w:listEntry w:val=\"ENTRY\"/></w:ddList></w:ffData></w:fldChar></w:r>" +
            "<w:r><w:instrText> FORMDROPDOWN </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r>" + result + "</w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
        Assert.Equal(filled, pdf.GetPage(1).Text.Contains("ENTRY", StringComparison.Ordinal));
        Assert.Equal(result.Contains("imagedata", StringComparison.Ordinal) ? 1 : 0, pdf.GetPage(1).NumberOfImages);
    }

    // A stored result that a tracked change removed counts only where its markup is shown.
    [Theory]
    [InlineData(WordPdfMarkupView.Inline, "<w:delText>STORED</w:delText>", false)]
    [InlineData(WordPdfMarkupView.Final, "<w:delText>STORED</w:delText>", true)]
    // The first end of the field is removed too, so the text after it still belongs to the result.
    [InlineData(WordPdfMarkupView.Final, "<w:fldChar w:fldCharType=\"end\"/></w:r></w:del><w:r><w:t>STORED</w:t></w:r><w:del w:id=\"2\" w:author=\"A\" w:date=\"2024-01-01T00:00:00Z\"><w:r>", false)]
    [InlineData(WordPdfMarkupView.Final, "<w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\" type=\"#_x0000_t75\" style=\"width:20pt;height:20pt\"><v:imagedata r:id=\"{image}\"/></v:shape></w:pict>", true)]
    public void SaveAsPdf_DropDownWithARemovedResultIsFilledIn(WordPdfMarkupView view, string result, bool filled) {
        using WordDocument document = Load("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:enabled/><w:ddList><w:listEntry w:val=\"ENTRY\"/></w:ddList></w:ffData></w:fldChar></w:r>" +
            "<w:r><w:instrText> FORMDROPDOWN </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:del w:id=\"1\" w:author=\"A\" w:date=\"2024-01-01T00:00:00Z\"><w:r>" + result +
            "</w:r></w:del><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { Markup = view }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(filled, pdf.GetPage(1).Text.Contains("ENTRY", StringComparison.Ordinal));
        Assert.Equal(!filled, pdf.GetPage(1).Text.Contains("STORED", StringComparison.Ordinal));
    }
}
