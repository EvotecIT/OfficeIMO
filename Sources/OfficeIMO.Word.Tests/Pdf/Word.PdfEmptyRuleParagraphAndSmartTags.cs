using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_EmptyParagraphWithOnlyABottomBorderKeepsTheLineOfItsMark() {
        const string zeroSpacing = "<w:spacing w:before=\"0\" w:after=\"0\"/>";
        static string Body(string emptyParagraphBorder) =>
            "<w:p><w:pPr>" + zeroSpacing + "</w:pPr><w:r><w:t>RuleBefore</w:t></w:r></w:p>" +
            "<w:p><w:pPr>" + emptyParagraphBorder + zeroSpacing + "</w:pPr></w:p>" +
            "<w:p><w:pPr>" + zeroSpacing + "</w:pPr><w:r><w:t>RuleAfter</w:t></w:r></w:p>";

        double withRule = RenderEmptyParagraphGap(Body("<w:pBdr><w:bottom w:val=\"single\" w:sz=\"18\" w:space=\"1\" w:color=\"000000\"/></w:pBdr>"));
        double withoutRule = RenderEmptyParagraphGap(Body(string.Empty));

        // The empty line stays; the rule adds only its 1pt space and 2.25pt width below it.
        Assert.InRange(withRule - withoutRule, 2.5D, 4.5D);
    }

    private static double RenderEmptyParagraphGap(string body) {
        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        double before = Assert.Single(words, word => word.Text == "RuleBefore").BoundingBox.Bottom;
        double after = Assert.Single(words, word => word.Text == "RuleAfter").BoundingBox.Bottom;
        return before - after;
    }

    [Fact]
    public void SaveAsPdf_DrawsTheTextOfNestedSmartTagsInParagraphsAndCells() {
        const string smartTag =
            "<w:smartTag w:uri=\"urn:schemas-microsoft-com:office:smarttags\" w:element=\"Street\">" +
            "<w:smartTagPr><w:attr w:name=\"kind\" w:val=\"street\"/></w:smartTagPr>" +
            "<w:smartTag w:uri=\"urn:schemas-microsoft-com:office:smarttags\" w:element=\"PlaceName\">" +
            "<w:r><w:t>TaggedStreet</w:t></w:r></w:smartTag></w:smartTag>";
        string body =
            "<w:p><w:r><w:t xml:space=\"preserve\">Office </w:t></w:r>" + smartTag + "</w:p>" +
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" +
            "<w:tr><w:tc><w:p><w:r><w:t xml:space=\"preserve\">Cell </w:t></w:r>" + smartTag + "</w:p></w:tc></w:tr></w:tbl><w:p/>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        string text = string.Join(" ", pdf.GetPage(1).GetWords().Select(word => word.Text));
        Assert.Contains("Office TaggedStreet", text);
        Assert.Contains("Cell TaggedStreet", text);
        Assert.DoesNotContain("street", text);
    }
    // An empty neighbour that only holds a page break is consumed as a flow break, so the paragraph above keeps its own rule.
    [Theory]
    [InlineData("")]
    [InlineData("<w:r><w:br w:type=\"page\"/></w:r>")]
    public void SaveAsPdf_EmptyRuleParagraphClosesTheBorderGroupOfTheParagraphAbove(string neighbor) {
        const string bottom = "<w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"000000\"/></w:pBdr>";
        string body =
            "<w:p><w:pPr>" + bottom + "</w:pPr><w:r><w:t>Title</w:t></w:r></w:p>" +
            "<w:p><w:pPr>" + bottom + "</w:pPr>" + neighbor + "</w:p>" +
            "<w:p><w:r><w:t>After</w:t></w:r></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        var pdf = global::OfficeIMO.Pdf.PdfDocument.Load(new MemoryStream(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes()));
        byte[] png = pdf.Render.Pages(new global::OfficeIMO.Pdf.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = global::OfficeIMO.Pdf.PdfPageSelection.From(1).ToPageSelector() })[0].Bytes!;
        Assert.True(global::OfficeIMO.Drawing.OfficePngReader.TryDecode(png, out var page));
        byte[] pixels = page!.GetPixels();
        // Right of the short words only the rules are dark; count the separate dark bands down that column.
        int x = page.Width - 100, bands = 0;
        bool inBand = false;
        for (int y = 0; y < page.Height / 3; y++) {
            int offset = (y * page.Width + x) * 4;
            bool dark = pixels[offset] < 128 && pixels[offset + 1] < 128 && pixels[offset + 2] < 128;
            if (dark && !inBand) bands++;
            inBand = dark;
        }
        Assert.Equal(1, bands);
    }

    [Fact]
    public void SaveAsPdf_EmptyBoxedParagraphStaysInsideTheBorderGroupAroundIt() {
        const string box = "<w:pBdr><w:top w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"000000\"/>" +
            "<w:left w:val=\"single\" w:sz=\"4\" w:space=\"4\" w:color=\"000000\"/>" +
            "<w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"1\" w:color=\"000000\"/>" +
            "<w:right w:val=\"single\" w:sz=\"4\" w:space=\"4\" w:color=\"000000\"/></w:pBdr>" +
            "<w:spacing w:before=\"0\" w:after=\"0\"/>";
        static string Body(string middle) =>
            "<w:p><w:pPr>" + box + "</w:pPr><w:r><w:t>BoxFirst</w:t></w:r></w:p>" +
            "<w:p><w:pPr>" + box + "</w:pPr>" + middle + "</w:p>" +
            "<w:p><w:pPr>" + box + "</w:pPr><w:r><w:t>BoxLast</w:t></w:r></w:p>";

        // The empty paragraph takes one line, exactly like a paragraph with text, and adds no border padding.
        Assert.Equal(RenderBoxGap(Body("<w:r><w:t>BoxMiddle</w:t></w:r>")), RenderBoxGap(Body(string.Empty)), 1);

        using WordDocument document = LoadReviewMarkupDocument(Body(string.Empty));
        var pdf = global::OfficeIMO.Pdf.PdfDocument.Load(new MemoryStream(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes()));
        byte[] png = pdf.Render.Pages(new global::OfficeIMO.Pdf.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = global::OfficeIMO.Pdf.PdfPageSelection.From(1).ToPageSelector() })[0].Bytes!;
        Assert.True(global::OfficeIMO.Drawing.OfficePngReader.TryDecode(png, out var page));
        byte[] pixels = page!.GetPixels();
        // Right of the words only the group's top and bottom edges cross this column.
        int x = page.Width - 150, bands = 0;
        bool inBand = false;
        for (int y = 0; y < page.Height / 3; y++) {
            int offset = (y * page.Width + x) * 4;
            bool dark = pixels[offset] < 128 && pixels[offset + 1] < 128 && pixels[offset + 2] < 128;
            if (dark && !inBand) bands++;
            inBand = dark;
        }
        Assert.Equal(2, bands);

        static double RenderBoxGap(string body) {
            using WordDocument document = LoadReviewMarkupDocument(body);
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            var words = pdf.GetPage(1).GetWords().ToList();
            return Assert.Single(words, word => word.Text == "BoxFirst").BoundingBox.Bottom -
                Assert.Single(words, word => word.Text == "BoxLast").BoundingBox.Bottom;
        }
    }

    [Fact]
    public void SaveAsPdf_ShadedEmptyParagraphPaintsItsLine() {
        string body =
            "<w:p><w:r><w:t>ShadeBefore</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"000000\"/></w:pPr></w:p>" +
            "<w:p><w:r><w:t>ShadeAfter</w:t></w:r></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        var pdf = global::OfficeIMO.Pdf.PdfDocument.Load(new MemoryStream(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes()));
        byte[] png = pdf.Render.Pages(new global::OfficeIMO.Pdf.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = global::OfficeIMO.Pdf.PdfPageSelection.From(1).ToPageSelector() })[0].Bytes!;
        Assert.True(global::OfficeIMO.Drawing.OfficePngReader.TryDecode(png, out var page));
        byte[] pixels = page!.GetPixels();
        // Right of the words, the only dark run down this column is the empty paragraph's filled line.
        int x = page.Width - 150, dark = 0;
        for (int y = 0; y < page.Height / 3; y++) {
            int offset = (y * page.Width + x) * 4;
            if (pixels[offset] < 128 && pixels[offset + 1] < 128 && pixels[offset + 2] < 128) dark++;
        }
        Assert.InRange(dark, 10, 20);
    }

    [Theory]
    [InlineData("section")]
    [InlineData("hidden")]
    public void SaveAsPdf_UndrawnEmptyParagraphLeavesTheBorderGroupEdges(string variant) {
        const string bottom = "<w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"000000\"/>";
        const string box = "<w:pBdr><w:top w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"000000\"/>" +
            "<w:left w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:color=\"000000\"/>" + bottom +
            "<w:right w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:color=\"000000\"/></w:pBdr>";
        // A section mark and a hidden mark draw nothing, so the visible paragraph next to them keeps its own edges.
        string body = variant == "section"
            ? "<w:p><w:pPr><w:pBdr>" + bottom + "</w:pBdr></w:pPr><w:r><w:t>Title</w:t></w:r></w:p>" +
              "<w:p><w:pPr><w:pBdr>" + bottom + "</w:pBdr><w:sectPr/></w:pPr></w:p>" +
              "<w:p><w:r><w:t>After</w:t></w:r></w:p>"
            : "<w:p><w:pPr>" + box + "<w:rPr><w:vanish/></w:rPr></w:pPr></w:p>" +
              "<w:p><w:pPr>" + box + "</w:pPr><w:r><w:t>Boxed</w:t></w:r></w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        var pdf = global::OfficeIMO.Pdf.PdfDocument.Load(new MemoryStream(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes()));
        byte[] png = pdf.Render.Pages(new global::OfficeIMO.Pdf.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = global::OfficeIMO.Pdf.PdfPageSelection.From(1).ToPageSelector() })[0].Bytes!;
        Assert.True(global::OfficeIMO.Drawing.OfficePngReader.TryDecode(png, out var page));
        byte[] pixels = page!.GetPixels();
        int x = page.Width - 150, bands = 0;
        bool inBand = false;
        for (int y = 0; y < page.Height / 3; y++) {
            int offset = (y * page.Width + x) * 4;
            bool dark = pixels[offset] < 128 && pixels[offset + 1] < 128 && pixels[offset + 2] < 128;
            if (dark && !inBand) bands++;
            inBand = dark;
        }
        Assert.Equal(variant == "section" ? 1 : 2, bands);
    }

    [Fact]
    public void SaveAsPdf_EmptyRuleParagraphAtAPageStartKeepsTheLineOfItsMark() {
        const string spacing = "<w:spacing w:before=\"240\" w:after=\"0\"/>";
        const string border = "<w:pBdr><w:bottom w:val=\"single\" w:sz=\"18\" w:space=\"1\" w:color=\"000000\"/></w:pBdr>";
        static double AfterTop(string emptyParagraphBorder, bool modern) {
            // The first page's paragraph has no space after, so Word 2010 keeps the whole 12pt.
            string body = "<w:p><w:pPr><w:spacing w:after=\"0\"/></w:pPr><w:r><w:t>FirstPage</w:t></w:r></w:p>" +
                "<w:p><w:pPr><w:pageBreakBefore/>" + emptyParagraphBorder + spacing + "</w:pPr></w:p>" +
                "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr><w:r><w:t>RuleAfter</w:t></w:r></w:p>";
            using WordDocument document = LoadReviewMarkupDocument(body);
            if (!modern) document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            var page = pdf.GetPage(2);
            return page.Height - Assert.Single(page.GetWords(), word => word.Text == "RuleAfter").BoundingBox.Top;
        }

        // Word 2010 keeps the 12pt space before after page-break-before, like any paragraph there; the empty line
        // stays and the rule adds its 1pt space and 2.25pt width below it.
        double legacy = AfterTop(border, modern: false);
        Assert.InRange(legacy - AfterTop(string.Empty, modern: false), 2.5D, 4.5D);
        // Word 2013 drops that space at the page start: the rule's line and border stay, the 12pt goes.
        Assert.Equal(legacy - 12D, AfterTop(border, modern: true), 0.5D);
    }

    [Theory]
    [InlineData(14D)]
    [InlineData(0D)]
    public void SaveAsPdf_RuleLeadingOffsetMovesToTheNextPageWithItsStroke(double leadingOffset) {
        // 110pt of content: the 14pt intro line and 81pt after it leave 15pt, room for a 14pt offset but not its 3pt stroke.
        var options = new OfficeIMO.Pdf.PdfCreateOptions {
            PageSetup = {
                Size = new OfficeIMO.Pdf.PdfPageSize(OfficeIMO.OfficeLength.Points(260), OfficeIMO.OfficeLength.Points(170)),
                Margins = { Left = OfficeIMO.OfficeLength.Points(30), Right = OfficeIMO.OfficeLength.Points(30), Top = OfficeIMO.OfficeLength.Points(30), Bottom = OfficeIMO.OfficeLength.Points(30) }
            },
            DefaultFont = OfficeIMO.Pdf.PdfStandardFont.Helvetica,
            DefaultFontSize = OfficeIMO.OfficeLength.Points(10),
            DefaultParagraphStyle = new OfficeIMO.Pdf.PdfParagraphStyle {
                LineHeight = 1.4, SpacingBefore = OfficeIMO.OfficeLength.Zero, SpacingAfter = OfficeIMO.OfficeLength.Zero, WidowControl = false
            }
        };
        byte[] bytes = OfficeIMO.Pdf.PdfDocument.Create(options)
            .Paragraph(p => p.AddText("IntroMarker"), style: new OfficeIMO.Pdf.PdfParagraphStyle { SpacingAfter = OfficeIMO.OfficeLength.Points(81) })
            .HR(style: new OfficeIMO.Pdf.PdfHorizontalRuleStyle {
                Thickness = OfficeIMO.OfficeLength.Points(3), SpacingBefore = OfficeIMO.OfficeLength.Zero,
                SpacingAfter = OfficeIMO.OfficeLength.Zero, LeadingOffset = leadingOffset
            })
            .ToBytes();

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        if (leadingOffset == 0D) {
            // Without an offset the stroke fits under the intro line.
            Assert.Equal(1, pdf.NumberOfPages);
            return;
        }
        // The offset and stroke move together: nothing is drawn on page 1 and the stroke sits 14pt below the top margin.
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.DoesNotContain(pdf.GetPage(1).Paths, path => path.IsStroked);
        var stroke = Assert.Single(pdf.GetPage(2).Paths, path => path.IsStroked).GetBoundingRectangle()!.Value;
        Assert.InRange(stroke.Bottom, 124.5D - 0.5D, 124.5D + 0.5D);
    }
}
