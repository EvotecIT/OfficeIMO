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

    [Theory]
    [InlineData(".2026", "2026.")]
    [InlineData("12-", "-12")]
    [InlineData("-12", "-12")]
    [InlineData("-.5", "-.5")]
    [InlineData("3.5", "3.5")]
    public void NumbersOfARightToLeftLineKeepTheirSignAndEndTheSentence(string painted, string logical) =>
        Assert.Equal(logical, PdfTextDirectionAnalysis.RestoreNumberPunctuation(painted));

    [Fact]
    public void RightToLeftLettersPlacedOneByOneCountAsOneWord() {
        // Three Latin words, an Arabic word whose font does not join its letters, painted from its first letter on, and a Hebrew word.
        var direction = new PdfTextDirectionAnalysis.PaintedDirection();
        direction.Add(new PdfTextSpan("one two three", "F1", 12, 30, 700, 70));
        for (int index = 0; index < 4; index++) direction.Add(new PdfTextSpan("\u0633\u0644\u0627\u0645".Substring(index, 1), "F1", 12, 130 - index * 6, 700, 6));
        for (int index = 0; index < 2; index++) direction.Add(new PdfTextSpan("\u05D1\u05D0".Substring(index, 1), "F1", 12, 145 + index * 6, 700, 6));

        Assert.Equal(PdfReadingDirection.LeftToRight, direction.Resolve(PdfReadingDirection.RightToLeft));
    }

    [Fact]
    public void SupplementaryRightToLeftLettersCountAsTheEndsOfALine() {
        // Phoenician words around one Latin word, painted from left to right.
        // .NET Framework does not know the letters of scripts added to Unicode later, such as Adlam.
        const string phoenician = "\uD802\uDD00\uD802\uDD01";
        PdfTextSpan[] spans = Enumerable.Range(0, 5).Select(index => new PdfTextSpan(index == 2 ? "abc" : phoenician, "F1", 12, 50 + index * 16, 700, 12)).ToArray();
        var direction = new PdfTextDirectionAnalysis.PaintedDirection();
        foreach (PdfTextSpan span in spans) direction.Add(span);

        Assert.Equal(PdfReadingDirection.RightToLeft, direction.Resolve(PdfReadingDirection.LeftToRight));
    }

    [Theory]
    [InlineData(true, "Region of the country", "Main source of income",
        "Northern coastal region|Southern mountain area|Eastern border district|Western island group|Central lowland plain",
        "Fishing and shipbuilding|Forestry and winter sport|Trade and light industry|Tourism and wine growing|Farming and food making")]
    [InlineData(false, "Decision of the council", "Plan for the building",
        "The council met in spring|and agreed that the road|needs a second bridge for|people who walk to school|every day of the week",
        "Work on the bridge starts|when the snow has melted|and will take about three|months if the weather is|kind to the builders")]
    [InlineData(true, "\u5730\u533A\u540D\u79F0\u548C\u6240\u5728\u7684\u4F4D\u7F6E", "\u4E3B\u8981\u6536\u5165\u6765\u6E90\u548C\u884C\u4E1A",
        "\u5317\u90E8\u6CBF\u6D77\u5730\u533A\u4EE5\u53CA\u9644\u8FD1\u7684\u5C9B\u5C7F|\u5357\u90E8\u5C71\u533A\u4EE5\u53CA\u5927\u7247\u68EE\u6797\u5730\u5E26|\u4E1C\u90E8\u8FB9\u5883\u5730\u533A\u4EE5\u53CA\u6CB3\u8C37\u5730\u5E26|\u897F\u90E8\u7FA4\u5C9B\u4EE5\u53CA\u51E0\u4E2A\u6E14\u6E2F\u57CE\u9547|\u4E2D\u90E8\u5E73\u539F\u4EE5\u53CA\u6E56\u6CCA\u5468\u56F4\u5730\u533A",
        "\u6D77\u6D0B\u6E14\u4E1A\u4EE5\u53CA\u5927\u578B\u9020\u8239\u5DE5\u4E1A|\u6797\u4E1A\u4EE5\u53CA\u51AC\u5B63\u4F53\u80B2\u65C5\u6E38\u670D\u52A1|\u8FB9\u5883\u8D38\u6613\u4EE5\u53CA\u8F7B\u5DE5\u4E1A\u52A0\u5DE5\u533A|\u65C5\u6E38\u4E1A\u4EE5\u53CA\u8461\u8404\u79CD\u690D\u548C\u917F\u9152|\u519C\u4E1A\u4EE5\u53CA\u5404\u79CD\u98DF\u54C1\u52A0\u5DE5\u884C\u4E1A")]
    [InlineData(false, "\u5E02\u8BAE\u4F1A\u7684\u51B3\u5B9A\u548C\u7406\u7531", "\u5927\u6865\u5EFA\u8BBE\u7684\u8BA1\u5212\u4E66",
        "\u5E02\u8BAE\u4F1A\u5728\u4ECA\u5E74\u6625\u5929\u5F00\u4F1A\uFF0C\u4E00\u81F4\u540C|\u610F\u5728\u8FD9\u6761\u8DEF\u4E0A\u518D\u5EFA\u4E00\u5EA7\u65B0\u7684\u5927\u6865|\u3002\u8FD9\u6837\u6BCF\u5929\u8D70\u8DEF\u53BB\u4E0A\u5B66\u7684\u5B66\u751F\u5C31|\u4F1A\u66F4\u52A0\u5B89\u5168\uFF0C\u4ED6\u4EEC\u7684\u7236\u6BCD\u548C\u8001\u5E08|\u4E5F\u5C31\u80FD\u591F\u653E\u5FC3\u4E86\uFF0C\u5927\u5BB6\u90FD\u5F88\u9AD8\u5174",
        "\u7B49\u5230\u5C71\u4E0A\u7684\u96EA\u5316\u4E86\u4EE5\u540E\u5C31\u4F1A\u5F00\u59CB|\u65BD\u5DE5\uFF0C\u5982\u679C\u5929\u6C14\u4E00\u76F4\u90FD\u6BD4\u8F83\u597D\uFF0C|\u5927\u7EA6\u9700\u8981\u4E09\u4E2A\u6708\u7684\u65F6\u95F4\u624D\u80FD\u5B8C\u6210|\u3002\u5DE5\u4EBA\u4F1A\u5728\u767D\u5929\u5DE5\u4F5C\uFF0C\u665A\u4E0A\u8FD9\u6761|\u8DEF\u4F1A\u5F00\u653E\uFF0C\u8F66\u8F86\u8FD8\u662F\u53EF\u4EE5\u901A\u8FC7\u7684")]
    public void BoldHeadingsOverSeparateEntriesMakeATableButOverWrappedTextDoNot(bool isTable, string leftHeading, string rightHeading,
        string leftLines, string rightLines) {
        string[] left = leftLines.Split('|'), right = rightLines.Split('|');
        var spans = new List<PdfTextSpan> {
            new PdfTextSpan(leftHeading, "F2", 10, 50, 700, 120, baseFont: "Helvetica-Bold"),
            new PdfTextSpan(rightHeading, "F2", 10, 230, 700, 120, baseFont: "Helvetica-Bold")
        };
        for (int row = 0; row < left.Length; row++) {
            spans.Add(new PdfTextSpan(left[row], "F1", 10, 50, 686 - row * 14, 120));
            spans.Add(new PdfTextSpan(right[row], "F1", 10, 230, 686 - row * 14, 120));
        }

        PdfLogicalPage page = Assert.Single(ReadPages(spans.ToArray()));

        if (isTable) Assert.Equal(6, Assert.Single(page.Tables).Rows.Count);
        else Assert.Empty(page.Tables);
    }

    [Fact]
    public void RowsOfFiguresAreComparedWithinThePageBudget() {
        // Three rows of figures that no table owns: each cell looks for the cells above it.
        PdfUnderstandingLine[] lines = Enumerable.Range(0, 3).SelectMany(row => Enumerable.Range(0, 400).Select(cell =>
            Line(700 - row * 14, new PdfTextSpan("12", "F1", 10, cell * 20, 700 - row * 14, 12)))).ToArray();

        AssertStopsAtBudget(100_000, context => PdfAdvancedUnderstandingStages.PageSegmentation.Segment(context, lines));
    }

    [Fact]
    public void WordsOfLinesAcrossAGutterCountTowardsThePageBudget() {
        var lines = new List<PdfUnderstandingLine>();
        for (int row = 0; row < 12; row++) {
            foreach (double x in new[] { 50D, 250D }) lines.Add(Line(700 - row * 14, new PdfTextSpan("Words that fill the column", "F1", 10, x, 700 - row * 14, 150)));
        }
        // No word lies in the gutter itself, so every word of the line is looked at.
        lines.Add(Line(650, Enumerable.Range(0, 50_000).Select(index => new PdfTextSpan("a", "F1", 10, index % 2 == 0 ? 50 : 250, 650, 5)).ToArray()));

        AssertStopsAtBudget(40_000, context => PdfAdvancedUnderstandingStages.FindColumnGutters(context, lines));
    }

    private static PdfUnderstandingLine Line(double y, params PdfTextSpan[] runs) => new(runs.Select(run =>
        new PdfUnderstandingWord(run.Text, run.X, run.X + run.Advance, y, run.FontSize, 0D, new[] { run })).ToArray());

    private static void AssertStopsAtBudget(long budget, Action<PdfUnderstandingPageContext> read) {
        PdfReadPage page = PdfReadDocument.Open(PdfDocument.Create().Paragraph(p => p.AddText("placeholder")).ToBytes()).Pages[0];
        PdfUnderstandingPageContext Context(long units) => new(page, 1, new PdfTextLayoutOptions(), 1_000_000, 1_000_000, units);
        read(Context(10_000_000));
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => read(Context(budget)));
        Assert.Equal(nameof(PdfUnderstandingPipelineOptions.MaxWorkUnitsPerPage), error.LimitName);
    }

    [Fact]
    public void APieceOfASplitRunEndsWhereItsOwnTextEnds() {
        // The last row is one run across the drawn first divider. The second divider is not drawn there.
        string rules = "50 640 m 350 640 l 50 670 m 350 670 l 50 700 m 350 700 l 50 730 m 350 730 l 50 640 m 50 730 l 350 640 m 350 730 l " +
            "150 640 m 150 730 l 250 670 m 250 730 l S\n";
        string text = "BT /F1 11 Tf 1 0 0 1 60 710 Tm (Region) Tj 1 0 0 1 160 710 Tm (Sold) Tj 1 0 0 1 260 710 Tm (Left) Tj " +
            "1 0 0 1 60 680 Tm (North) Tj 1 0 0 1 160 680 Tm (12) Tj 1 0 0 1 260 680 Tm (15) Tj " +
            "1 0 0 1 60 650 Tm 65 Tw (South coast) Tj 0 Tw 1 0 0 1 260 650 Tm (25) Tj ET";

        PdfLogicalTable table = Assert.Single(Assert.Single(PdfDocument.Load(ContentPdf(rules + text)).Read().Pages).Tables);

        Assert.Equal(new[] { "South", "coast", "25" }, table.Rows[table.Rows.Count - 1]);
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
    // One drawn cell with a word space between its runs is one text, a wide gap parts two headings.
    [InlineData(710, "Results for one yr", 151, "Regions", "Results for one yr Regions")]
    [InlineData(710, "Results for one yr", 171, "Regions", "Results for one yr")]
    [InlineData(710, "Yearly results of all", 156, "Regions", "Yearly results of all", "0 1 -1 0")]
    public void TextOverAnUndrawnDividerStaysTogetherUnlessAWideGapPartsIt(double rightY, string left, double rightX, string right, string expected,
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
