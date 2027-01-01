using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_SetsAnEquationInAFooterBesideTheNumberOfEachPage() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("First");
        document.AddPageBreak();
        document.AddParagraph("Second");
        WordParagraph footer = document.PageSetup.Footer.AddParagraph("Foot ");
        footer.AddEquation(TypesetFraction.Replace("<m:oMath>", "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\">"));
        footer.AddText(" page ").AddField(WordFieldType.Page);

        using PdfPigDocument? pdf = ExportEquationStory(document);
        if (pdf == null) return;
        Assert.Equal(2, pdf.NumberOfPages);
        foreach (UglyToad.PdfPig.Content.Page page in pdf.GetPages()) {
            AssertFractionIsSet(page);
            double baseline = page.Letters.First(letter => letter.Value == "F" && letter.Location.Y < 100D).StartBaseLine.Y;
            string line = string.Concat(page.Letters.Where(letter => Math.Abs(letter.StartBaseLine.Y - baseline) < 0.5D)
                .OrderBy(letter => letter.Location.X).Select(letter => letter.Value));
            Assert.EndsWith("page " + page.Number, line, StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_SetsTheEquationOfANoteAtTheFootOfItsPageOrAfterColumns(bool olderColumns) {
        const string mark = "<w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr>";
        // The paragraph that refers to the note has an equation of its own.
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t xml:space=\"preserve\">Body </w:t></w:r><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath><w:r>" + mark + "<w:footnoteReference w:id=\"1\"/></w:r></w:p>" +
            "<w:p><w:r><w:t>End</w:t></w:r></w:p>",
            footnotesXml: "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
                "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>" +
                "<w:footnote w:id=\"1\"><w:p><w:r>" + mark + "<w:footnoteRef/></w:r><w:r><w:t xml:space=\"preserve\"> Note </w:t></w:r>" + TypesetFraction + "</w:p></w:footnote>");
        if (olderColumns) {
            // These notes follow the text of the section.
            document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
            document.Sections[0].ColumnCount = 2;
        }

        using PdfPigDocument? pdf = ExportEquationStory(document);
        if (pdf == null) return;
        UglyToad.PdfPig.Content.Page page = Assert.Single(pdf.GetPages());
        AssertFractionIsSet(page);
        if (olderColumns) return;
        // The number stands in the text and before the note, which lies at the bottom margin.
        List<UglyToad.PdfPig.Content.Letter> numbers = page.Letters.Where(letter => letter.Value == "1").OrderBy(letter => letter.Location.Y).ToList();
        Assert.Equal(2, numbers.Count);
        UglyToad.PdfPig.Content.Letter note = page.Letters.Single(letter => letter.Value == "N");
        Assert.InRange(note.StartBaseLine.Y, 72D, 100D);
        Assert.True(numbers[0].Location.X < note.Location.X && Math.Abs(numbers[0].Location.Y - note.Location.Y) < 10D);
    }

    [Fact]
    public void SaveAsPdf_AnEquationInALinkIsOneLinkOnItsLine() {
        const string bookmark = "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:r><w:t>Target</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t xml:space=\"preserve\">Go </w:t></w:r><w:hyperlink w:anchor=\"target\"><m:oMath><m:r><m:t>a+b+c=d</m:t></m:r></m:oMath></w:hyperlink>" +
            "<w:r><w:t xml:space=\"preserve\"> there</w:t></w:r></w:p>" + bookmark);

        using PdfPigDocument? pdf = ExportEquationStory(document);
        if (pdf == null) return;
        UglyToad.PdfPig.Content.Page page = pdf.GetPage(1);
        UglyToad.PdfPig.Annotations.Annotation link = Assert.Single(page.GetAnnotations());
        Assert.Equal(UglyToad.PdfPig.Annotations.AnnotationType.Link, link.Type);
        var math = page.Letters.Where(letter => letter.Value.Length > 1 || letter.Value is "+" or "=").ToList();
        Assert.All(math, letter => Assert.InRange((letter.StartBaseLine.X + letter.EndBaseLine.X) / 2D, link.Rectangle.Left, link.Rectangle.Right));
        Assert.True(page.Letters.First(letter => letter.Value == "t").Location.X >= link.Rectangle.Right - 0.5D);
    }

    [Fact]
    public void SaveAsPdf_TwoEquationsWithTheSameLinkAreTwoLinks() {
        const string link = "<w:hyperlink w:anchor=\"target\"><m:oMath><m:r><m:t>a+b</m:t></m:r></m:oMath></w:hyperlink>";
        using WordDocument document = LoadReviewMarkupDocument("<w:p>" + link + "<w:r><w:t>.</w:t></w:r>" + link + "</w:p>" +
            "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"target\"/><w:r><w:t>Target</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>");

        using PdfPigDocument? pdf = ExportEquationStory(document);
        if (pdf == null) return;
        UglyToad.PdfPig.Content.Page page = pdf.GetPage(1);
        var links = page.GetAnnotations().OrderBy(item => item.Rectangle.Left).ToList();
        Assert.Equal(2, links.Count);
        UglyToad.PdfPig.Content.Letter dot = page.Letters.Single(letter => letter.Value == ".");
        Assert.InRange((dot.StartBaseLine.X + dot.EndBaseLine.X) / 2D, links[0].Rectangle.Right, links[1].Rectangle.Left);
    }

    // One run may hold the end of a page number field, a line break and more text; a field may also store no result.
    [Theory]
    [InlineData("<w:r><w:br/></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/><w:instrText> PAGE </w:instrText><w:fldChar w:fldCharType=\"separate\"/><w:t>7</w:t><w:fldChar w:fldCharType=\"end\"/><w:br/><w:t>Suffix</w:t></w:r>")]
    [InlineData("<w:r><w:br/></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/><w:instrText> PAGE </w:instrText><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:br/><w:t>Suffix</w:t></w:r>")]
    public void SaveAsPdf_AFieldBesideAnEquationKeepsTheBreaksAroundIt(string field) {
        using WordDocument document = LoadImportedLayoutDocument("<w:p><w:r><w:t>Body</w:t></w:r></w:p>", "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + ImportedLayoutPageMargins,
            "<w:ftr " + SilentOmissionNamespaces + " xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><w:p>" + TypesetFraction + field + "</w:p><w:p><w:r><w:t>End</w:t></w:r></w:p></w:ftr>");

        using PdfPigDocument? pdf = ExportEquationStory(document);
        if (pdf == null) return;
        UglyToad.PdfPig.Content.Page page = Assert.Single(pdf.GetPages());
        double Baseline(string value) => page.Letters.Single(letter => letter.Value == value).StartBaseLine.Y;
        Assert.DoesNotContain(page.Letters, letter => letter.Value == "7");
        double number = Baseline("1"), suffix = Baseline("S"), end = Baseline("E");
        Assert.True(number - suffix > 5D);
        // Three single lines follow each other: a repeated break would leave one empty.
        Assert.InRange(suffix - end, 5D, (number - suffix) * 1.8D);
        Assert.InRange(number - suffix, 5D, 25D);
    }

    [Fact]
    public void SaveAsPdf_AFieldWithoutARunStaysAfterTheEquationInFrontOfIt() {
        using WordDocument document = LoadImportedLayoutDocument("<w:p><w:r><w:t>Body</w:t></w:r></w:p>", "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + ImportedLayoutPageMargins,
            "<w:ftr " + SilentOmissionNamespaces + " xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><w:p>" + TypesetFraction +
            "<w:fldSimple w:instr=\" PAGE \"/></w:p></w:ftr>");

        using PdfPigDocument? pdf = ExportEquationStory(document);
        if (pdf == null) return;
        UglyToad.PdfPig.Content.Page page = Assert.Single(pdf.GetPages());
        double fraction = page.Letters.Single(letter => letter.Value.Length > 1 && PlainMathText(letter.Value) == "p").Location.X;
        Assert.True(page.Letters.Single(letter => letter.Value == "1").Location.X > fraction);
    }

    /// <summary>The exported document, or null on a host without a mathematical font, where the linear text stays and is reported.</summary>
    private static PdfPigDocument? ExportEquationStory(WordDocument document) {
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }, out OfficeConversionReport report);
        if (report.Diagnostics.Any(item => item.Code == "native-equation-linear-text" && item.Message.Contains("no math font"))) return null;
        Assert.DoesNotContain(report.Diagnostics, item => item.Code is "native-equation-linear-text" or "native-footnote-content-omitted");
        return PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }

    private static void AssertFractionIsSet(UglyToad.PdfPig.Content.Page page) {
        UglyToad.PdfPig.Content.Letter Find(string value) => page.Letters.Single(letter => letter.Value.Length > 1 && PlainMathText(letter.Value) == value);
        Assert.True(Find("p").StartBaseLine.Y > Find("q").StartBaseLine.Y + 2D, "The numerator stands above the denominator.");
    }
}
