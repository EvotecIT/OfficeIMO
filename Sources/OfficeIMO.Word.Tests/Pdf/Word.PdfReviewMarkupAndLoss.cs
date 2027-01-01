using System.IO.Compression;
using System.Text;
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string ReviewMarkupWordNamespaces =
        "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
        "xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" " +
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
        "xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" " +
        "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
        "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"";

    private const string ReviewMarkupRevision = "w:author=\"Reviewer\" w:date=\"2026-12-03T21:09:00Z\"";

    private const string ReviewMarkupQuadraticFormula =
        "<m:oMath><m:r><m:t>x=</m:t></m:r><m:f><m:num><m:r><m:t>-b</m:t></m:r></m:num><m:den><m:r><m:t>2a</m:t></m:r></m:den></m:f></m:oMath>";

    [Theory]
    [InlineData("", "", 3)]
    [InlineData("<w:type w:val=\"continuous\"/>", "", 3)]
    [InlineData("", ReviewMarkupQuadraticFormula, 4)]
    [InlineData("", "<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"1\"/></w:r>", 4)]
    public void SaveAsPdf_PageBreakBeforeAnEmptySectionBreakAddsNoPage(string secondSectionType, string terminatorContent, int pages) {
        const string margins = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" " +
            "w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";
        string body =
            "<w:p><w:r><w:t>First</w:t></w:r></w:p>" +
            "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>" +
            "<w:p><w:pPr><w:sectPr>" + margins + "</w:sectPr></w:pPr>" + terminatorContent + "</w:p>" +
            "<w:p><w:pPr><w:sectPr>" + secondSectionType + margins + "</w:sectPr></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>" +
            "<w:p><w:r><w:t>Third</w:t></w:r></w:p>";

        string footnotes =
            "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
            "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>" +
            "<w:footnote w:id=\"1\"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:footnote>";
        using WordDocument document = LoadReviewMarkupDocument(body, footnotesXml: footnotes);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Final);
        // A section break paragraph with an equation or a note reference keeps the page break before it.
        Assert.Equal(pages, pdf.NumberOfPages);
        Assert.Contains(pdf.GetPage(pages - 1).GetWords(), word => word.Text == "Second");
    }

    [Theory]
    [InlineData(WordPdfMarkupView.Inline, 2)]
    [InlineData(WordPdfMarkupView.Final, 1)]
    public void SaveAsPdf_MarkupKeepsADeletedPageBreak(WordPdfMarkupView view, int pages) {
        string body =
            "<w:p><w:r><w:t>Before</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:rPr><w:del w:id=\"3\" " + ReviewMarkupRevision + "/></w:rPr></w:pPr>" +
            "<w:del w:id=\"4\" " + ReviewMarkupRevision + "><w:r><w:br w:type=\"page\"/></w:r></w:del></w:p>" +
            "<w:p><w:r><w:t>After</w:t></w:r></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, view);
        Assert.Equal(pages, pdf.NumberOfPages);
        Assert.Contains(pdf.GetPage(pages).GetWords(), word => word.Text == "After");
    }

    [Theory]
    [InlineData("<w:delText>After</w:delText>")]
    [InlineData("<w:noBreakHyphen/>")]
    public void SaveAsPdf_InlineMarkupKeepsDeletedContentAroundADeletedPageBreak(string afterBreak) {
        string body =
            "<w:p><w:del w:id=\"4\" " + ReviewMarkupRevision + "><w:r><w:delText>Before</w:delText><w:br w:type=\"page\"/>" +
            afterBreak + "</w:r></w:del></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains(pdf.GetPage(1).GetWords(), word => word.Text == "Before");
        Assert.NotEmpty(pdf.GetPage(2).Letters);
    }

    [Fact]
    public void SaveAsPdf_MarkupShowsParagraphDeletedAsAWholeAndFinalLeavesNoLine() {
        string body =
            "<w:p><w:r><w:t>Paragraph one stays.</w:t></w:r></w:p>" +
            "<w:p><w:r><w:t>Paragraph two stays.</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:rPr><w:del w:id=\"3\" " + ReviewMarkupRevision + "/></w:rPr></w:pPr>" +
            "<w:del w:id=\"4\" " + ReviewMarkupRevision + "><w:r><w:delText>Paragraph three is deleted.</w:delText></w:r></w:del></w:p>" +
            "<w:p><w:r><w:t>Paragraph four stays.</w:t></w:r></w:p>";

        using (WordDocument markup = LoadReviewMarkupDocument(body)) {
            using PdfPigDocument pdf = OpenReviewMarkupPdf(markup, WordPdfMarkupView.Inline);
            var words = pdf.GetPage(1).GetWords().ToList();
            var three = Assert.Single(words, word => word.Text == "three");
            Assert.True(IsReviewMarkupColor(three), "The deleted paragraph is drawn in the revision colour.");
            double two = Assert.Single(words, word => word.Text == "two").BoundingBox.Bottom;
            double four = Assert.Single(words, word => word.Text == "four").BoundingBox.Bottom;
            Assert.True(two > three.BoundingBox.Bottom && three.BoundingBox.Bottom > four);
        }

        using (WordDocument final = LoadReviewMarkupDocument(body)) {
            using PdfPigDocument pdf = OpenReviewMarkupPdf(final, WordPdfMarkupView.Final);
            var words = pdf.GetPage(1).GetWords().ToList();
            Assert.DoesNotContain(words, word => word.Text == "three");
            double one = Assert.Single(words, word => word.Text == "one").BoundingBox.Bottom;
            double two = Assert.Single(words, word => word.Text == "two").BoundingBox.Bottom;
            double four = Assert.Single(words, word => word.Text == "four").BoundingBox.Bottom;
            Assert.InRange(two - four, one - two - 0.1D, one - two + 0.1D);
        }
    }

    // Nothing rebuilds the fields of a deleted table of contents, so it stays the text that was stored.
    [Fact]
    public void SaveAsPdf_MarkupShowsADeletedTableOfContentsAsStored() {
        const string mark = "<w:rPr><w:del w:id=\"3\" " + ReviewMarkupRevision + "/></w:rPr>";
        static string Code(string type) => "<w:r><w:fldChar w:fldCharType=\"" + type + "\"/></w:r>";
        string body = "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Table of Contents\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>" +
            "<w:p><w:pPr>" + mark + "</w:pPr><w:del w:id=\"4\" " + ReviewMarkupRevision + ">" + Code("begin") +
            "<w:r><w:delInstrText xml:space=\"preserve\"> TOC \\o \"1-3\" </w:delInstrText></w:r>" + Code("separate") +
            "<w:r><w:delText>Stored</w:delText></w:r>" + Code("end") + "</w:del></w:p></w:sdtContent></w:sdt>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>Chapter</w:t></w:r></w:p>";
        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        Assert.Equal(new[] { "Stored", "Chapter" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    // A table of contents whose old field is deleted but which has a live one is still made from the headings.
    [Fact]
    public void SaveAsPdf_MarkupRebuildsATableOfContentsWithALiveSimpleField() {
        string body = "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Table of Contents\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>" +
            "<w:p><w:del w:id=\"4\" " + ReviewMarkupRevision + "><w:r><w:delInstrText xml:space=\"preserve\"> TOC \\o \"1-2\" </w:delInstrText></w:r></w:del>" +
            "<w:fldSimple w:instr=\" TOC \\o &quot;1-3&quot; \"><w:r><w:t>Stored</w:t></w:r></w:fldSimple></w:p></w:sdtContent></w:sdt>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>Chapter</w:t></w:r></w:p>";
        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        string[] words = pdf.GetPage(1).GetWords().Select(word => word.Text).ToArray();
        Assert.DoesNotContain("Stored", words);
        Assert.Equal(2, words.Count(word => word.StartsWith("Chapter", StringComparison.Ordinal)));
    }

    [Fact]
    public void SaveAsPdf_MarkupShowsDeletedTableRowText() {
        static string Cell(string text, bool deleted) => deleted
            ? "<w:tc><w:p><w:pPr><w:rPr><w:del w:id=\"20\" " + ReviewMarkupRevision + "/></w:rPr></w:pPr>" +
              "<w:del w:id=\"21\" " + ReviewMarkupRevision + "><w:r><w:delText>" + text + "</w:delText></w:r></w:del></w:p></w:tc>"
            : "<w:tc><w:p><w:r><w:t>" + text + "</w:t></w:r></w:p></w:tc>";
        string body =
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>" +
            "<w:tr>" + Cell("Alpha", false) + Cell("1", false) + "</w:tr>" +
            "<w:tr><w:trPr><w:del w:id=\"19\" " + ReviewMarkupRevision + "/></w:trPr>" + Cell("Beta", true) + Cell("2", true) + "</w:tr>" +
            "<w:tr>" + Cell("Gamma", false) + Cell("3", false) + "</w:tr>" +
            "</w:tbl><w:p/>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        var words = pdf.GetPage(1).GetWords().ToList();
        var beta = Assert.Single(words, word => word.Text == "Beta");
        Assert.True(IsReviewMarkupColor(beta));
        Assert.True(IsReviewMarkupColor(Assert.Single(words, word => word.Text == "2")));
        Assert.False(IsReviewMarkupColor(Assert.Single(words, word => word.Text == "Gamma")));
    }

    [Fact]
    public void SaveAsPdf_MarkupKeepsRevisionsInParagraphWithEquation() {
        string body =
            "<w:p><w:ins w:id=\"1\" " + ReviewMarkupRevision + "><w:r><w:t xml:space=\"preserve\">Inserted text: </w:t></w:r></w:ins>" +
            ReviewMarkupQuadraticFormula +
            "<w:del w:id=\"2\" " + ReviewMarkupRevision + "><w:r><w:delText xml:space=\"preserve\"> removed</w:delText></w:r></w:del></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.True(IsReviewMarkupColor(Assert.Single(words, word => word.Text == "Inserted")));
        Assert.True(IsReviewMarkupColor(Assert.Single(words, word => word.Text == "removed")));
        Assert.False(IsReviewMarkupColor(Assert.Single(words, word => PlainMathText(word.Text).StartsWith("x", StringComparison.Ordinal))));
    }

    [Theory]
    [InlineData(WordPdfMarkupView.Inline, true, true)]
    [InlineData(WordPdfMarkupView.Final, false, true)]
    [InlineData(WordPdfMarkupView.Inline, true, false)]
    [InlineData(WordPdfMarkupView.Final, false, false)]
    public void SaveAsPdf_DeletedContentControlTextFollowsTheView(WordPdfMarkupView view, bool shown, bool controlInsideDeletion) {
        string deletedRun = "<w:r><w:delText>ControlDeleted</w:delText></w:r>";
        string deletion(string content) => "<w:del w:id=\"1\" " + ReviewMarkupRevision + ">" + content + "</w:del>";
        string control(string content) => "<w:sdt><w:sdtPr><w:alias w:val=\"Field\"/></w:sdtPr><w:sdtContent>" + content + "</w:sdtContent></w:sdt>";
        string body = "<w:p><w:r><w:t xml:space=\"preserve\">Before </w:t></w:r>" +
            (controlInsideDeletion ? deletion(control(deletedRun)) : control(deletion(deletedRun))) +
            "<w:r><w:t xml:space=\"preserve\"> After</w:t></w:r></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, view);
        var words = pdf.GetPage(1).GetWords().ToList();
        if (shown) Assert.True(IsReviewMarkupColor(Assert.Single(words, word => word.Text == "ControlDeleted")), string.Join("|", words.Select(word => word.Text)));
        else Assert.DoesNotContain(words, word => word.Text.Contains("ControlDeleted"));
        Assert.Contains(words, word => word.Text == "After");
    }

    [Theory]
    [InlineData(WordPdfMarkupView.Final, false)]
    [InlineData(WordPdfMarkupView.Inline, true)]
    public void SaveAsPdf_DeletedMathInsideAnEquationFollowsTheView(WordPdfMarkupView view, bool shown) {
        string body =
            "<w:p><w:r><w:t xml:space=\"preserve\">Formula </w:t></w:r><m:oMath><m:r><m:t>KeptMath</m:t></m:r>" +
            "<w:del w:id=\"1\" " + ReviewMarkupRevision + "><m:r><m:t>GoneMath</m:t></m:r></w:del></m:oMath></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        Assert.DoesNotContain("GoneMath", Assert.Single(document.Equations).Text);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, view);
        string text = PlainMathText(pdf.GetPage(1).Text);
        Assert.Contains("KeptMath", text);
        Assert.Equal(shown, text.Contains("GoneMath"));
    }

    [Fact]
    public void SaveAsPdf_FinalViewReportsParagraphMarkRowAndFormattingRevisions() {
        // No inserted or deleted runs: only a deleted paragraph mark, an inserted row and a formatting change.
        string body =
            "<w:p><w:pPr><w:rPr><w:del w:id=\"1\" " + ReviewMarkupRevision + "/></w:rPr></w:pPr><w:r><w:t>Joined</w:t></w:r></w:p>" +
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>" +
            "<w:tr><w:trPr><w:ins w:id=\"2\" " + ReviewMarkupRevision + "/></w:trPr><w:tc><w:p><w:r><w:t>Row</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
            "<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id=\"3\" " + ReviewMarkupRevision + "><w:rPr/></w:rPrChange></w:rPr><w:t>Bolded</w:t></w:r></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using (document.ToPdf(new WordPdfExportOptions { Markup = WordPdfMarkupView.Final }, out OfficeConversionReport final))
            Assert.Contains(final.Diagnostics, diagnostic => diagnostic.Code == "tracked-revisions-projected");
        using (document.ToPdf(new WordPdfExportOptions { Markup = WordPdfMarkupView.Inline }, out OfficeConversionReport markup)) {
            Assert.Contains(markup.Diagnostics, diagnostic => diagnostic.Code == "tracked-formatting-changes-not-shown");
            Assert.True(markup.HasLoss);
        }
    }

    /// <summary>Set mathematics uses mathematical italic letters; this returns the plain letters they stand for.</summary>
    private static string PlainMathText(string text) => text.Normalize(System.Text.NormalizationForm.FormKC);

    [Fact]
    public void SaveAsPdf_CountsEquationsOnlyInReferencedNotes() {
        string equationNote(string id, string text) =>
            "<w:footnote w:id=\"" + id + "\"><w:p><m:oMath><m:r><m:t>" + text + "</m:t></m:r></m:oMath></w:p></w:footnote>";
        string footnotes =
            "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
            "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>" +
            equationNote("1", "a=b") + equationNote("2", "c=d") + equationNote("3", "e=f");
        // Note 2 is referenced only from hidden text, so it is not drawn; note 3 is not referenced at all.
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"1\"/></w:r>" +
            "<w:r><w:rPr><w:vanish/><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"2\"/></w:r></w:p>",
            footnotesXml: footnotes);

        // Without a math font every equation that is written stays text and is counted.
        using (document.ToPdf(new WordPdfExportOptions { PdfOptions = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() } }, out OfficeConversionReport report)) {
            var equations = Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == "native-equation-linear-text");
            Assert.StartsWith("1 ", equations.Message, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void SaveAsPdf_DoesNotCountEquationsInAnUnselectedCompatibilityChoice() {
        // The renderer selects the fallback, so the equation in the unsupported Choice is never written.
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t xml:space=\"preserve\">Before </w:t></w:r>" +
            "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:zz=\"urn:officeimo:unsupported\">" +
            "<mc:Choice Requires=\"zz\"><m:oMath><m:r><m:t>x=y</m:t></m:r></m:oMath></mc:Choice>" +
            "<mc:Fallback><w:r><w:t>FallbackText</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p>");

        using (document.ToPdf(null, out OfficeConversionReport report))
            Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == "native-equation-linear-text");
    }

    [Fact]
    public void SaveAsPdf_FinalViewDoesNotCountEquationsInNotesReferencedOnlyFromDeletedText() {
        string footnotes =
            "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
            "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>" +
            "<w:footnote w:id=\"1\"><w:p><m:oMath><m:r><m:t>a=b</m:t></m:r></m:oMath></w:p></w:footnote>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t>Body</w:t></w:r><w:del w:id=\"7\" " + ReviewMarkupRevision + "><w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr>" +
            "<w:footnoteReference w:id=\"1\"/></w:r></w:del></w:p>",
            footnotesXml: footnotes);

        using (document.ToPdf(new WordPdfExportOptions { Markup = WordPdfMarkupView.Final }, out OfficeConversionReport report))
            Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == "native-equation-linear-text");
    }

    [Theory]
    [InlineData(WordPdfMarkupView.Final, false)]
    [InlineData(WordPdfMarkupView.Inline, true)]
    public void SaveAsPdf_DeletedEquationBesideACurrentOneFollowsTheView(WordPdfMarkupView view, bool shown) {
        string body =
            "<w:p><m:oMath><m:r><m:t>KeptEquation</m:t></m:r></m:oMath>" +
            "<w:del w:id=\"1\" " + ReviewMarkupRevision + "><m:oMath><m:r><m:t>GoneEquation</m:t></m:r></m:oMath></w:del></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, view);
        string text = PlainMathText(pdf.GetPage(1).Text);
        Assert.Contains("KeptEquation", text);
        Assert.Equal(shown, text.Contains("GoneEquation"));
    }

    [Fact]
    public void SaveAsPdf_MarkupStrikesADeletedOperatorWithoutText() {
        const string equation = "<m:oMath><m:nary><m:naryPr><m:chr m:val=\"\u2211\"/></m:naryPr><m:sub/><m:sup/><m:e/></m:nary></m:oMath>";
        int Lines(string body) {
            using WordDocument document = LoadReviewMarkupDocument("<w:p>" + body + "</w:p>");
            using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
            return pdf.GetPage(1).Paths.Select(path => path.GetBoundingRectangle()).Count(bounds => bounds is { Height: < 3D, Width: > 5D });
        }
        Assert.Equal(Lines(equation) + 1, Lines("<w:del w:id=\"1\" " + ReviewMarkupRevision + ">" + equation + "</w:del>"));
    }

    [Fact]
    public void SaveAsPdf_MarkupStrikesADeletedEquationWithABraceBelow() {
        const string equation = "<m:oMath><m:groupChr><m:e><m:r><m:t>abcdefgh+ijklmnop</m:t></m:r></m:e></m:groupChr></m:oMath>";
        using WordDocument document = LoadReviewMarkupDocument("<w:p><w:del w:id=\"1\" " + ReviewMarkupRevision + ">" + equation + "</w:del></w:p>");
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        Assert.Contains("abcdefgh", PlainMathText(string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value))));
    }

    // Word sets a changed equation in the revision colour: a deleted one struck through, one that moved away struck twice, and an inserted one without the
    // underline of inserted text. The change stands around the equation or inside its runs.
    [Theory]
    [InlineData("del", 1, false)]
    [InlineData("ins", 0, false)]
    [InlineData("moveFrom", 2, false)]
    [InlineData("moveTo", 0, false)]
    [InlineData("del", 1, true)]
    [InlineData("ins", 0, true)]
    public void SaveAsPdf_MarkupColorsRevisedEquationsAndStrikesDeletedOnes(string revision, int strikes, bool inRun) {
        string start = "<w:" + revision + " w:id=\"1\" " + ReviewMarkupRevision + ">", end = "</w:" + revision + ">";
        string body = "<w:p><m:oMath><m:r><m:t>KeptEquation</m:t></m:r></m:oMath>" + (inRun
            ? "<m:oMath><m:r>" + start + "<m:t>RevisedEquation</m:t>" + end + "</m:r></m:oMath>"
            : start + "<m:oMath><m:r><m:t>RevisedEquation</m:t></m:r></m:oMath>" + end) + "</w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        var page = pdf.GetPage(1);
        // The two equations sit side by side, so their letters are found in the page text rather than as words.
        var letters = page.Letters.ToList();
        string pageText = string.Concat(letters.Select(letter => PlainMathText(letter.Value)));
        List<UglyToad.PdfPig.Content.Letter> Letters(string text) {
            int start = pageText.IndexOf(text, StringComparison.Ordinal);
            Assert.True(start >= 0, pageText);
            return letters.Skip(start).Take(text.Length).ToList();
        }
        bool moved = revision.StartsWith("move", StringComparison.Ordinal);
        bool Marked(UglyToad.PdfPig.Content.Letter letter) {
            var (r, g, b) = letter.Color.ToRGBValues();
            // A move has its own green.
            return moved ? g > 0.3 && r < 0.3 : r > 0.6 && g < 0.3 && b < 0.3;
        }
        Assert.DoesNotContain(Letters("KeptEquation"), Marked);
        var revisedLetters = Letters("RevisedEquation");
        Assert.All(revisedLetters, letter => Assert.True(Marked(letter)));

        // A strike crosses the letters; an underline would sit below their baseline.
        double left = revisedLetters.Min(letter => letter.GlyphRectangle.Left), right = revisedLetters.Max(letter => letter.GlyphRectangle.Right);
        double bottom = revisedLetters.Min(letter => letter.StartBaseLine.Y), top = revisedLetters.Max(letter => letter.GlyphRectangle.Top);
        var lines = page.Paths.Select(path => path.GetBoundingRectangle()).Where(bounds => bounds.HasValue).Select(bounds => bounds!.Value)
            .Where(bounds => bounds.Height < 3D && bounds.Width > 10D && bounds.Left < right && bounds.Right > left).ToList();
        Assert.Equal(strikes, lines.Count(line => line.Centroid.Y > bottom + 1D && line.Centroid.Y < top));
        Assert.DoesNotContain(lines, line => line.Centroid.Y < bottom + 1D && line.Centroid.Y > bottom - 4D);
        Assert.Single(ChangeBars(page));
    }

    [Fact]
    public void SaveAsPdf_MarkupShowsAParagraphDeletedInsideCustomXml() {
        string body =
            "<w:p><w:r><w:t>Kept</w:t></w:r></w:p>" +
            "<w:p><w:customXml w:element=\"note\"><w:del w:id=\"1\" " + ReviewMarkupRevision + "><w:r><w:delText>WrappedGone</w:delText></w:r></w:del></w:customXml></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        Assert.True(IsReviewMarkupColor(Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "WrappedGone")));
    }

    [Fact]
    public void SaveAsPdf_MarkupShowsRevisionsInsideHyperlinks() {
        string body =
            "<w:p><w:hyperlink w:anchor=\"target\"><w:r><w:t xml:space=\"preserve\">LinkKept </w:t></w:r>" +
            "<w:ins w:id=\"1\" " + ReviewMarkupRevision + "><w:r><w:t xml:space=\"preserve\">LinkInserted </w:t></w:r></w:ins>" +
            "<w:del w:id=\"2\" " + ReviewMarkupRevision + "><w:r><w:delText>LinkDeleted</w:delText></w:r></w:del></w:hyperlink></w:p>" +
            "<w:p><w:bookmarkStart w:id=\"0\" w:name=\"target\"/><w:r><w:t>Target</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.False(IsReviewMarkupColor(Assert.Single(words, word => word.Text == "LinkKept")));
        Assert.True(IsReviewMarkupColor(Assert.Single(words, word => word.Text == "LinkInserted")));
        Assert.True(IsReviewMarkupColor(Assert.Single(words, word => word.Text == "LinkDeleted")));
    }

    [Theory]
    [InlineData(WordPdfMarkupView.Final)]
    [InlineData(WordPdfMarkupView.Inline)]
    public void SaveAsPdf_ReportsCommentsThatThePdfLeavesOut(WordPdfMarkupView view) {
        string body =
            "<w:p><w:commentRangeStart w:id=\"0\"/><w:r><w:t>Commented words.</w:t></w:r><w:commentRangeEnd w:id=\"0\"/>" +
            "<w:r><w:commentReference w:id=\"0\"/></w:r><w:r><w:commentReference w:id=\"1\"/></w:r></w:p>";
        string comments = "<w:comments " + ReviewMarkupWordNamespaces + ">" +
            "<w:comment w:id=\"0\" " + ReviewMarkupRevision + "><w:p><w:r><w:t>First comment</w:t></w:r></w:p></w:comment>" +
            "<w:comment w:id=\"1\" " + ReviewMarkupRevision + "><w:p><w:r><w:t>A reply</w:t></w:r></w:p></w:comment>" +
            "</w:comments>";

        using WordDocument document = LoadReviewMarkupDocument(body, comments);
        using (document.ToPdf(new WordPdfExportOptions { Markup = view }, out OfficeConversionReport report)) {
            OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == "comments-omitted");
            Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
            Assert.StartsWith("2 comment(s)", diagnostic.Message, StringComparison.Ordinal);
            Assert.True(report.HasLoss);
        }
    }

    [Fact]
    public void SaveAsPdf_InlineChartAfterTextIsDrawnBelowThatText() {
        // A chart as wide as the text column cannot share the line, so it wraps below the text.
        using WordDocument document = CreateTextThenChartDocument(fillerParagraphs: 0, keepWithNext: false, chartWidthPixels: 600);
        Assert.Contains(document.Paragraphs, item => item.Chart != null &&
            document.Paragraphs.Any(other => other.Node() == item.Node() && other.Text == "TextBeforeChart"));

        using PdfPigDocument pdf = OpenAuditPdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        double text = Assert.Single(words, word => word.Text == "TextBeforeChart").BoundingBox.Bottom;
        double title = Assert.Single(words, word => word.Text == "ChartAfterText").BoundingBox.Bottom;
        double after = Assert.Single(words, word => word.Text == "ParagraphAfterChart").BoundingBox.Bottom;
        Assert.True(text > title, "The paragraph text comes before the chart that follows it.");
        Assert.True(title > after);
    }

    [Fact]
    public void SaveAsPdf_NarrowInlineChartAfterTextSharesItsLine() {
        using WordDocument document = CreateTextThenChartDocument(fillerParagraphs: 0, keepWithNext: false, chartWidthPixels: 360);
        using PdfPigDocument pdf = OpenAuditPdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        var text = Assert.Single(words, word => word.Text == "TextBeforeChart").BoundingBox;
        var title = Assert.Single(words, word => word.Text == "ChartAfterText").BoundingBox;
        // The chart follows the text on its line, and the text sits on the line's baseline at the chart's foot.
        Assert.True(title.Left > text.Right, "The chart is drawn after the text on the same line.");
        Assert.True(title.Bottom > text.Top, "The chart rises above the text that shares its line.");
    }

    [Fact]
    public void SaveAsPdf_TrailingInlineChartKeepsParagraphWithNext() {
        // Move the paragraph down the page one line at a time: whatever the break position,
        // a keep-with-next paragraph's trailing chart stays on the page of the paragraph after it.
        for (int filler = 0; filler <= 40; filler++) {
            using WordDocument document = CreateTextThenChartDocument(filler, keepWithNext: true);
            using PdfPigDocument pdf = OpenAuditPdf(document);
            int titlePage = pdf.GetPages().First(page => page.GetWords().Any(word => word.Text == "ChartAfterText")).Number;
            int afterPage = pdf.GetPages().First(page => page.GetWords().Any(word => word.Text == "ParagraphAfterChart")).Number;
            Assert.True(titlePage == afterPage, "Filler " + filler + ": chart on page " + titlePage + ", next paragraph on page " + afterPage + ".");
        }
    }

    [Theory]
    [InlineData(true, 1)]
    [InlineData(false, 0)]
    public void SaveAsPdf_CountsEquationsOnlyInRenderedHeaders(bool differentFirstPage, int expected) {
        var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            source.AddParagraph("Body without equations.");
            _ = source.PageSetup.Header;
            source.PageSetup.DifferentFirstPage = true;
            source.PageSetup.FirstPageHeader!.AddParagraph("FirstHeaderMarker");
            source.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            foreach (ZipArchiveEntry entry in archive.Entries.Where(item => item.FullName.StartsWith("word/header", StringComparison.Ordinal)).ToList()) {
                string xml = ReadReviewMarkupEntry(archive, entry.FullName);
                if (!xml.Contains("FirstHeaderMarker")) continue;
                if (!xml.Contains("xmlns:m=")) xml = xml.Replace("<w:hdr ", "<w:hdr xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" ");
                int run = xml.LastIndexOf("<w:r", xml.IndexOf("FirstHeaderMarker", StringComparison.Ordinal), StringComparison.Ordinal);
                int runEnd = xml.IndexOf("</w:r>", run, StringComparison.Ordinal) + "</w:r>".Length;
                ReplaceReviewMarkupEntry(archive, entry.FullName, xml.Substring(0, run) + ReviewMarkupQuadraticFormula + xml.Substring(runEnd));
            }
            if (!differentFirstPage) {
                string document = ReadReviewMarkupEntry(archive, "word/document.xml");
                ReplaceReviewMarkupEntry(archive, "word/document.xml", document.Replace("<w:titlePg/>", string.Empty).Replace("<w:titlePg />", string.Empty));
            }
        }
        package.Position = 0;
        using WordDocument loaded = WordDocument.Load(package);
        Assert.Equal(differentFirstPage, loaded.PageSetup.DifferentFirstPage);
        using (loaded.ToPdf(new WordPdfExportOptions { PdfOptions = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() } }, out OfficeConversionReport report)) {
            int count = report.Diagnostics.Count(item => item.Code == "native-equation-linear-text");
            Assert.Equal(expected, count);
        }
    }

    /// <summary>
    /// A paragraph with text and then an inline pie chart, written the way Word saves a chart
    /// inserted at the end of a paragraph, after <paramref name="fillerParagraphs"/> lines of text.
    /// </summary>
    private static WordDocument CreateTextThenChartDocument(int fillerParagraphs, bool keepWithNext, int chartWidthPixels = 600) {
        var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            for (int index = 0; index < fillerParagraphs; index++) source.AddParagraph("Filler line " + index);
            source.AddParagraph("TextBeforeChart");
            source.AddChart(OfficeIMO.OfficeChartType.Pie,
                new OfficeIMO.OfficeChartData(new[] { "Passed", "Failed" }, new[] { new OfficeIMO.OfficeSeries("Values", new[] { 4D, 2D }) }),
                new WordChartOptions { Title = "ChartAfterText", Width = OfficeLength.Pixels(chartWidthPixels), Height = OfficeLength.Pixels(180) });
            source.AddParagraph("ParagraphAfterChart");
            source.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string xml = ReadReviewMarkupEntry(archive, "word/document.xml");
            int textAt = xml.IndexOf("TextBeforeChart", StringComparison.Ordinal);
            int textEnd = xml.IndexOf("</w:p>", textAt, StringComparison.Ordinal);
            int chartParagraph = xml.IndexOf("<w:p", textEnd + 1, StringComparison.Ordinal);
            int chartRun = xml.IndexOf("<w:r>", chartParagraph, StringComparison.Ordinal);
            if (chartRun < 0) chartRun = xml.IndexOf("<w:r ", chartParagraph, StringComparison.Ordinal);
            xml = xml.Remove(textEnd, chartRun - textEnd);
            if (keepWithNext) {
                int paragraphStart = Math.Max(xml.LastIndexOf("<w:p>", textAt, StringComparison.Ordinal),
                    xml.LastIndexOf("<w:p ", textAt, StringComparison.Ordinal));
                int tagEnd = xml.IndexOf('>', paragraphStart) + 1;
                int properties = xml.IndexOf("<w:pPr>", tagEnd, StringComparison.Ordinal);
                xml = properties >= 0 && properties < textAt
                    ? xml.Insert(properties + "<w:pPr>".Length, "<w:keepNext/>")
                    : xml.Insert(tagEnd, "<w:pPr><w:keepNext/></w:pPr>");
            }
            ReplaceReviewMarkupEntry(archive, "word/document.xml", xml);
        }
        package.Position = 0;
        return WordDocument.Load(package);
    }

    private static PdfPigDocument OpenReviewMarkupPdf(WordDocument document, WordPdfMarkupView view) =>
        PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { Markup = view })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));

    private static bool IsReviewMarkupColor(UglyToad.PdfPig.Content.Word word) {
        var (r, g, b) = word.Letters[0].Color.ToRGBValues();
        return r > 0.6 && g < 0.3 && b < 0.3;
    }

    /// <summary>
    /// Loads a document whose body (and optional comments part) is the given WordprocessingML,
    /// written the way Word saves revisions, so the tests read the same markup as a Word file.
    /// </summary>
    private static WordDocument LoadReviewMarkupDocument(string bodyXml, string? commentsXml = null, string? footnotesXml = null, string? sectionXml = null) {
        var package = new MemoryStream();
        using (WordDocument template = WordDocument.Create()) {
            template.AddParagraph("placeholder");
            template.Save(package);
        }

        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ReplaceReviewMarkupEntry(archive, "word/document.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document " + ReviewMarkupWordNamespaces + "><w:body>" +
                bodyXml + "<w:sectPr>" + (sectionXml ?? "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>") + "</w:sectPr></w:body></w:document>");
            if (commentsXml != null) {
                ReplaceReviewMarkupEntry(archive, "word/comments.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + commentsXml);
                string relationships = ReadReviewMarkupEntry(archive, "word/_rels/document.xml.rels");
                ReplaceReviewMarkupEntry(archive, "word/_rels/document.xml.rels", relationships.Replace("</Relationships>",
                    "<Relationship Id=\"rIdReviewComments\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"comments.xml\"/></Relationships>"));
                string contentTypes = ReadReviewMarkupEntry(archive, "[Content_Types].xml");
                ReplaceReviewMarkupEntry(archive, "[Content_Types].xml", contentTypes.Replace("</Types>",
                    "<Override PartName=\"/word/comments.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml\"/></Types>"));
            }
            if (footnotesXml != null) {
                ReplaceReviewMarkupEntry(archive, "word/footnotes.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:footnotes " + ReviewMarkupWordNamespaces + ">" + footnotesXml + "</w:footnotes>");
                string relationships = ReadReviewMarkupEntry(archive, "word/_rels/document.xml.rels");
                ReplaceReviewMarkupEntry(archive, "word/_rels/document.xml.rels", relationships.Replace("</Relationships>",
                    "<Relationship Id=\"rIdReviewFootnotes\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes\" Target=\"footnotes.xml\"/></Relationships>"));
                string contentTypes = ReadReviewMarkupEntry(archive, "[Content_Types].xml");
                ReplaceReviewMarkupEntry(archive, "[Content_Types].xml", contentTypes.Replace("</Types>",
                    "<Override PartName=\"/word/footnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml\"/></Types>"));
            }
        }

        package.Position = 0;
        return WordDocument.Load(package);
    }

    private static string ReadReviewMarkupEntry(ZipArchive archive, string name) {
        using var reader = new StreamReader(archive.GetEntry(name)!.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    private static void ReplaceReviewMarkupEntry(ZipArchive archive, string name, string content) {
        archive.GetEntry(name)?.Delete();
        using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(content);
    }
}
