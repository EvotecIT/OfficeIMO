using System.Linq;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfUnderstandingPipelineTests {
    private static string ReadSpans(params PdfTextSpan[] spans) => ReadSpans(null, spans);

    private static string ReadSpans(PdfTextLayoutOptions? layout, params PdfTextSpan[] spans) => Normalize(ReadResult(layout, spans).Text);

    private static IEnumerable<PdfLogicalPage> ReadPages(params PdfTextSpan[] spans) => ReadResult(null, spans).Pages;

    private static PdfDocumentReadResult ReadResult(PdfTextLayoutOptions? layout, PdfTextSpan[] spans) {
        PdfUnderstandingPipelineOptions options = PdfUnderstandingPipelineOptions.Structured();
        options.GlyphDecoding = new FixedGlyphStage(spans);
        byte[] pdf = PdfDocument.Create().Paragraph(p => p.AddText("placeholder")).ToBytes();
        return Read(pdf, options, layoutOptions: layout);
    }

    private static string Normalize(string text) =>
        string.Join(" ", text.Split(new[] { ' ', '\n', '\r', '\t' }, StringSplitOptions.RemoveEmptyEntries));

    private static byte[] ContentPdf(string content, string font = "Helvetica", string page = "") => Encoding.ASCII.GetBytes(string.Join("\n", new[] {
        "%PDF-1.4",
        "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
        "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
        "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] " + page + " /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
        "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
        "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /" + font + " >>", "endobj",
        "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF"
    }));

    [Fact]
    public void ArabicPresentationFormsReadAsLetters() {
        // Final, medial and initial forms of "salam", painted left to right.
        Assert.Equal("\u0633\u0644\u0627\u0645", ReadSpans(
            new PdfTextSpan("\uFEE1", "F1", 12, 100, 700, 8), new PdfTextSpan("\uFEFC", "F1", 12, 108, 700, 8), new PdfTextSpan("\uFEB3", "F1", 12, 116, 700, 10)));
    }

    [Fact]
    public void ColumnsSeparatedByANarrowGutterReadOneAfterTheOther() {
        // The line pitch differs, so some baselines of the two columns meet and others do not.
        string[] left = Enumerable.Range(1, 12).Select(row => "left column has running text " + row).ToArray();
        string[] right = Enumerable.Range(1, 12).Select(row => "right column has other text " + row).ToArray();
        var spans = left.Select((text, row) => new PdfTextSpan(text, "F1", 10, 50, 700 - row * 12, 240))
            .Concat(right.Select((text, row) => new PdfTextSpan(text, "F1", 10, 298, 700 - row * 13, 240))).ToArray();

        Assert.Equal(string.Join(" ", left.Concat(right)), ReadSpans(spans));
    }

    [Fact]
    public void RaisedAndLoweredWordsStayInTheirLine() {
        Assert.Equal("Water H2O and x2 end next line of text", ReadSpans(
            new PdfTextSpan("Water H", "F1", 12, 50, 700, 46), new PdfTextSpan("2", "F1", 7, 96.3, 697, 4), new PdfTextSpan("O and x", "F1", 12, 100.6, 700, 44),
            new PdfTextSpan("2", "F1", 7, 145, 705, 4), new PdfTextSpan("end", "F1", 12, 153, 700, 20),
            new PdfTextSpan("next line of text", "F1", 12, 50, 686, 90)));
    }

    [Fact]
    public void ScriptsStayApartUnderStricterMergeLimitsOrBetweenTwoLines() {
        PdfTextSpan[] lowered = {
            new PdfTextSpan("Water H", "F1", 12, 50, 700, 46), new PdfTextSpan("2", "F1", 7, 96.3, 697, 4), new PdfTextSpan("O", "F1", 12, 100.6, 700, 9)
        };
        Assert.Equal("Water H2O", ReadSpans(lowered));
        Assert.DoesNotContain("H2O", ReadSpans(new PdfTextLayoutOptions { LineMergeMax = OfficeLength.Points(1) }, lowered));

        // The mark is as close to the line above as to the one below.
        Assert.DoesNotContain("upper2", ReadSpans(
            new PdfTextSpan("upper", "F1", 12, 30, 700, 29), new PdfTextSpan("lower", "F1", 12, 30, 692, 29), new PdfTextSpan("2", "F1", 7, 59.3, 696, 4)));

        // A brace that spans several lines does not take in their words.
        Assert.Contains("first line second line", ReadSpans(
            new PdfTextSpan("{", "F1", 40, 30, 690, 19), new PdfTextSpan("first line", "F1", 10, 50, 706, 45), new PdfTextSpan("second line", "F1", 10, 50, 694, 55)));
    }

    [Theory]
    [InlineData("one", "two", 1.6D, "one two")]
    [InlineData("one", "two", 0.5D, "onetwo")]
    [InlineData("2019", "\u5E74\u5EA6", 1.6D, "2019\u5E74\u5EA6")]
    [InlineData("\uD840\uDC00", ",", 1.6D, "\uD840\uDC00,")]
    [InlineData("\uD801\uDC00", "\uD801\uDC01", 1.6D, "\uD801\uDC00\uD801\uDC01")]
    public void NarrowWordGapSeparatesWords(string left, string right, double gap, string expected) {
        PdfTextSpan[] spans = { new PdfTextSpan(left, "F1", 12, 50, 700, 20), new PdfTextSpan(right, "F1", 12, 70 + gap, 700, 20) };
        Assert.Equal(expected, ReadSpans(spans));
        Assert.Equal(expected, Assert.Single(TextLayoutEngine.BuildLines(spans.ToList(), new TextLayoutEngine.Options())).Text);
    }

    [Fact]
    public void WideCharacterSpacingSeparatesFigures() {
        // A form row placed with one string: 40 units of character spacing move each digit to its own column.
        byte[] pdf = ContentPdf("BT /F1 10 Tf 40 Tc 50 700 Td (123) Tj ET");

        Assert.Equal("1 2 3", Normalize(PdfDocument.Load(pdf).Read().Text));
        Assert.Equal("1 2 3", Normalize(PdfDocument.Load(pdf).Pages[0].ExtractText()));
        Assert.Equal("Title", PdfDocument.Load(ContentPdf("BT /F1 10 Tf 40 Tc 50 700 Td (Title) Tj ET")).Pages[0].ExtractText().Trim());
    }

    [Fact]
    public void ACodeWithoutTextKeepsItsWidthBetweenSeparatedFigures() {
        byte[] pdf = ContentPdf("BT /F1 10 Tf 40 Tc 50 700 Td (1A2) Tj ET",
            "Helvetica /FirstChar 49 /LastChar 65 /Widths [" + string.Join(" ", Enumerable.Repeat(500, 17)) + "] /Encoding << /Type /Encoding /Differences [65 /.notdef]");
        pdf = Encoding.ASCII.GetBytes(Encoding.ASCII.GetString(pdf).Replace("[65 /.notdef] >>", "[65 /.notdef] >> >>"));

        PdfTextSpan last = PdfDocument.Load(pdf).Pages[0].GetTextSpans().Single(span => span.Text == "2");
        Assert.Equal(140D, last.X, 3);
    }

    [Fact]
    public void SupplementaryRightToLeftLettersCountAsTheEndsOfALine() {
        // Adlam words around one Latin word, painted from left to right.
        const string adlam = "\uD83A\uDD00\uD83A\uDD01";
        PdfTextSpan[] spans = Enumerable.Range(0, 5).Select(index => new PdfTextSpan(index == 2 ? "abc" : adlam, "F1", 12, 50 + index * 16, 700, 12)).ToArray();
        var direction = new PdfTextDirectionAnalysis.PaintedDirection();
        foreach (PdfTextSpan span in spans) direction.Add(span);

        Assert.Equal(PdfReadingDirection.RightToLeft, direction.Resolve(PdfReadingDirection.LeftToRight));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void BoldHeadingsOverSeparateEntriesMakeATableButOverWrappedTextDoNot(bool entries) {
        string[] left = entries ? new[] { "Northern coastal region", "Southern mountain area", "Eastern border district", "Western island group", "Central lowland plain" }
            : new[] { "The council met in spring", "and agreed that the road", "needs a second bridge for", "people who walk to school", "every day of the week" };
        string[] right = entries ? new[] { "Fishing and shipbuilding", "Forestry and winter sport", "Trade and light industry", "Tourism and wine growing", "Farming and food making" }
            : new[] { "Work on the bridge starts", "when the snow has melted", "and will take about three", "months if the weather is", "kind to the builders" };
        var spans = new List<PdfTextSpan> {
            new PdfTextSpan(entries ? "Region of the country" : "Decision of the council", "F2", 10, 50, 700, 120, baseFont: "Helvetica-Bold"),
            new PdfTextSpan(entries ? "Main source of income" : "Plan for the building", "F2", 10, 230, 700, 120, baseFont: "Helvetica-Bold")
        };
        for (int row = 0; row < left.Length; row++) {
            spans.Add(new PdfTextSpan(left[row], "F1", 10, 50, 686 - row * 14, 120));
            spans.Add(new PdfTextSpan(right[row], "F1", 10, 230, 686 - row * 14, 120));
        }

        PdfLogicalPage page = Assert.Single(ReadPages(spans.ToArray()));

        if (entries) Assert.Equal(6, Assert.Single(page.Tables).Rows.Count);
        else Assert.Empty(page.Tables);
    }

    [Fact]
    public void Type1DifferencesWithoutABaseEncodingKeepTheStandardEncoding() {
        // 252 and 272 are quotation marks and 320 a dash in the standard encoding, but not in the Windows one.
        byte[] pdf = ContentPdf("BT /F1 12 Tf 50 700 Td (\\252A\\272\\320B) Tj ET", "Garamond /Encoding << /Type /Encoding /Differences [65 /C] >>");

        Assert.Equal("\u201CC\u201D\u2014B", PdfDocument.Load(pdf).Pages[0].ExtractText().Trim());
    }

    [Fact]
    public void UprightParagraphsOnATurnedPageReadInTheirOwnDirection() {
        string[] left = Enumerable.Range(1, 6).Select(row => "Left line " + row + " of an upright paragraph").ToArray();
        string[] right = Enumerable.Range(1, 6).Select(row => "Right line " + row + " of an upright paragraph").ToArray();
        string content = "BT /F1 11 Tf\n" +
            string.Concat(left.Select((text, row) => $"1 0 0 1 50 {700 - row * 14} Tm ({text}) Tj\n")) +
            string.Concat(right.Select((text, row) => $"1 0 0 1 320 {700 - row * 14} Tm ({text}) Tj\n")) + "ET";

        Assert.Equal(string.Join(" ", left.Concat(right)), Normalize(PdfDocument.Load(ContentPdf(content, page: "/Rotate 90")).Read().Text));
    }

    [Theory]
    [InlineData(710, "Yearly results of all", 156, "the regions", "Yearly results of all the regions")]
    [InlineData(710.2, "Yearly results of all", 156, "the regions", "Yearly results of all the regions")]
    [InlineData(710, "Results for one yr", 151, "Regions", "Results for one yr")]
    [InlineData(710, "Yearly results of all", 156, "Regions", "Yearly results of all", "0 1 -1 0")]
    public void OnlyTextThatRunsOverAnUndrawnDividerStaysTogether(double rightY, string left, double rightX, string right, string expected,
        string turn = "1 0 0 1") {
        // The heading row has no inner lines, but its second run starts past the divider of the rows below it.
        string rules = "50 640 m 350 640 l 50 670 m 350 670 l 50 700 m 350 700 l 50 730 m 350 730 l 50 640 m 50 730 l 350 640 m 350 730 l " +
            "150 640 m 150 700 l 250 640 m 250 700 l S\n";
        string text = FormattableString.Invariant($"BT /F1 11 Tf {turn} 60 710 Tm ({left}) Tj {turn} {rightX} {rightY} Tm ({right}) Tj ") +
            "1 0 0 1 60 680 Tm (North) Tj 1 0 0 1 160 680 Tm (12) Tj 1 0 0 1 260 680 Tm (15) Tj " +
            "1 0 0 1 60 650 Tm (South) Tj 1 0 0 1 160 650 Tm (22) Tj 1 0 0 1 260 650 Tm (25) Tj ET";

        PdfLogicalTable table = Assert.Single(Assert.Single(PdfDocument.Load(ContentPdf(rules + text)).Read().Pages).Tables);

        Assert.Contains(table.Rows, row => row.Any(cell => cell == expected));
    }
}
