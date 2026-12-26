using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    private static WordTable CreateRunningStoryTable(WordHeaderFooter story, string text, double height, WordTextDirection direction) {
        WordTable table = story.AddTable(1, 1, WordTableStyle.TableGrid);
        table.LayoutMode = WordTableLayoutMode.Fixed;
        table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635)));
        table.GridColumnWidths = new List<int> { 2400 }.Select(value => global::OfficeIMO.OfficeLength.Emus(checked((long)value * 635))).ToList();
        WordTableCell cell = table.Rows[0].Cells[0];
        cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(2400) * 635))); cell.TextDirection = direction;
        table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(((int)(height * 20)) / 20D);
        WordParagraph paragraph = cell.Paragraphs[0];
        paragraph.Text = text; paragraph.FontFamily = "Arial"; paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        story.AddParagraph();
        return table;
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, true, false)]
    [InlineData(true, false, false)]
    [InlineData(true, true, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, true)]
    [InlineData(true, false, true)]
    [InlineData(true, true, true)]
    public void RunningHeaderFooterTablePreservesBordersDirectionAndDocumentSource(bool footer, bool up, bool nativeDoc) {
        using WordDocument source = CreateJoinedParagraphDocument();
        source.AddParagraph("BODY");
        source.Sections[0].PageSetup.Margins.HeaderDistance = global::OfficeIMO.OfficeLength.Points(18D);
        source.Sections[0].PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(18D);
        WordHeaderFooter story = footer ? source.PageSetup.Footer : source.PageSetup.Header;
        CreateRunningStoryTable(story, "HEADER", 120,
            up ? WordTextDirection.BottomToTopLeftToRight : WordTextDirection.TopToBottomRightToLeft);
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        Assert.Empty(document.ValidateDocument());
        string StoryXml() => WordPartXml.Document(document).OuterXml +
            string.Concat(WordPartXml.Headers(document).Select(header => header.OuterXml)) +
            string.Concat(WordPartXml.Footers(document).Select(footer => footer.OuterXml));
        string before = StoryXml();
        using var pdf = OpenJoinedParagraphPdf(document);
        var page = Assert.Single(pdf.GetPages());
        Assert.Contains("HEADER", page.Text); Assert.Contains("BODY", page.Text);
        var letter = page.Letters.First(item => item.Value == "H");
        double vertical = letter.EndBaseLine.Y - letter.StartBaseLine.Y;
        Assert.True(up ? vertical > 1 : vertical < -1);
        var edges = page.Paths.Where(path => path.IsStroked)
            .Select(path => path.GetBoundingRectangle()).Where(bounds => bounds.HasValue).Select(bounds => bounds!.Value).ToArray();
        Assert.NotEmpty(edges);
        double top = edges.Max(edge => edge.Top), bottom = edges.Min(edge => edge.Bottom);
        Assert.InRange(top - bottom, 119.99, 120.01);
        if (!footer) {
            // The border lies below the header distance, so its center is half its width of 0.5 points lower.
            Assert.InRange(top, page.Height - 18.26, page.Height - 18.24);
            Assert.True(page.Letters.First(item => item.Value == "B").BoundingBox.Top < bottom);
        }
        Assert.Equal(before, StoryXml());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RunningHeaderFooterVariantsCalculateFieldsInsideTables(bool footer) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.Sections[0].PageSetup.Margins.HeaderDistance = global::OfficeIMO.OfficeLength.Points(18D);
        document.Sections[0].PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(18D);
        WordHeaderFooter[] stories = footer
            ? new WordHeaderFooter[] { document.PageSetup.FirstPageFooter, document.PageSetup.EvenPageFooter, document.PageSetup.Footer }
            : new WordHeaderFooter[] { document.PageSetup.FirstPageHeader, document.PageSetup.EvenPageHeader, document.PageSetup.Header };
        string[] labels = { "First", "Even", "Default" };
        double[] heights = { 24, 72, 120 };
        for (int index = 0; index < stories.Length; index++) {
            WordParagraph paragraph = CreateRunningStoryTable(stories[index], labels[index], heights[index],
                WordTextDirection.TopToBottomRightToLeft).Rows[0].Cells[0].Paragraphs[0];
            paragraph.Edit(p => p.Append(new W.SimpleField(new W.Run(new W.Text("999"))) { Instruction = " PAGE " },
                new W.Run(new W.Text("/")), new W.SimpleField(new W.Run(new W.Text("999"))) { Instruction = " NUMPAGES " }));
        }
        document.AddParagraph("BODY"); document.AddParagraph().AddBreak(WordBreakType.Page);
        document.AddParagraph("BODY"); document.AddParagraph().AddBreak(WordBreakType.Page); document.AddParagraph("BODY");
        Assert.Empty(document.ValidateDocument());
        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Equal(3, pdf.NumberOfPages);
        for (int index = 0; index < 3; index++) {
            string text = string.Concat(pdf.GetPage(index + 1).Letters.Select(letter => letter.Value));
            Assert.Contains(labels[index] + (index + 1) + "/3", text);
            Assert.DoesNotContain("999", text);
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void RunningHeaderFooterUncachedFieldsKeepIndividualNumberStylesAndLiteralBraces(bool footer, bool complex) {
        using WordDocument document = CreateJoinedParagraphDocument(); document.AddParagraph("BODY");
        WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        CreateRunningStoryTable(story, "TABLE", 24, WordTextDirection.LeftToRightTopToBottom);
        WordParagraph paragraph = story.AddParagraph("VISIBLE {page} ");
        if (complex) paragraph.Edit(p => p.Append(new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
            new W.Run(new W.FieldCode(" PAGE \\* roman ")), new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End })));
        else paragraph.Edit(p => p.Append(new W.SimpleField { Instruction = " PAGE \\* roman " }));
        paragraph.Edit(p => p.Append(new W.Run(new W.Text("/")), new W.SimpleField { Instruction = " NUMPAGES \\* Arabic " }));
        Assert.Empty(document.ValidateDocument());
        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Contains("VISIBLE {page} i/1", pdf.GetPage(1).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RunningHeaderFooterJoinedParagraphFieldsUseCurrentPageValues(bool footer) {
        using WordDocument document = CreateJoinedParagraphDocument();
        WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        CreateRunningStoryTable(story, "TABLE", 24, WordTextDirection.LeftToRightTopToBottom);
        WordParagraph first = story.AddParagraph("JOIN");
        first.Edit(p => p.Append(new W.SimpleField(new W.Run(new W.Text("999"))) { Instruction = " PAGE " }));
        HideJoinMark(first, true);
        story.AddParagraph("END");
        document.AddParagraph("BODY"); document.AddParagraph().AddBreak(WordBreakType.Page); document.AddParagraph("BODY");
        Assert.Empty(document.ValidateDocument());
        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Equal(2, pdf.NumberOfPages);
        for (int index = 1; index <= 2; index++) {
            Assert.Contains($"JOIN{index}END", pdf.GetPage(index).Text);
            Assert.DoesNotContain("999", pdf.GetPage(index).Text);
        }
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, true, false)]
    [InlineData(true, false, false)]
    [InlineData(true, true, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, true)]
    [InlineData(true, false, true)]
    [InlineData(true, true, true)]
    public void RunningHeaderFooterUnseparatedSectionCountRetainsVisibilityAndNumberStyle(bool footer, bool table, bool hidden) {
        using WordDocument document = CreateJoinedParagraphDocument();
        document.Sections[0].AddPageNumbering(5, WordNumberFormat.Decimal);
        WordHeaderFooter story = footer ? document.PageSetup.Footer : document.PageSetup.Header;
        WordParagraph paragraph = table
            ? CreateRunningStoryTable(story, string.Empty, 24, WordTextDirection.LeftToRightTopToBottom).Rows[0].Cells[0].Paragraphs[0]
            : story.AddParagraph();
        foreach (W.Run run in new[] {
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
            new W.Run(new W.FieldCode(" SECTIONPAGES \\* Roman ")),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End })
        }) {
            if (hidden) run.RunProperties = new W.RunProperties(new W.Vanish());
            paragraph.Edit(p => p.Append(run));
        }
        document.AddParagraph("BODY"); document.AddParagraph().AddBreak(WordBreakType.Page); document.AddParagraph("BODY");
        Assert.Empty(document.ValidateDocument());
        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Equal(2, pdf.NumberOfPages);
        foreach (var page in pdf.GetPages()) {
            if (hidden) Assert.DoesNotContain("II", page.Text);
            else Assert.Contains("II", page.Text);
            Assert.DoesNotContain("VI", page.Text);
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void RunningHeaderFooterPageNumberElementsSurviveDocxAndNativeImport(bool footer, bool nativeDoc) {
        using WordDocument source = CreateJoinedParagraphDocument();
        source.Sections[0].AddPageNumbering(5, WordNumberFormat.Decimal);
        WordHeaderFooter story = footer ? source.PageSetup.Footer : source.PageSetup.Header;
        WordParagraph paragraph = CreateRunningStoryTable(story, "PAGE", 24, WordTextDirection.LeftToRightTopToBottom).Rows[0].Cells[0].Paragraphs[0];
        paragraph.Edit(p => p.Append(new W.Run(new W.PageNumber()), new W.Run(new W.Text("/")),
            new W.SimpleField(new W.Run(new W.Text("999"))) { Instruction = " NUMPAGES " }));
        source.AddParagraph("BODY"); source.AddParagraph().AddBreak(WordBreakType.Page); source.AddParagraph("BODY");
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes(nativeDoc ? WordFileFormat.Doc : WordFileFormat.Docx)));
        Assert.Empty(document.ValidateDocument());
        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Equal(2, pdf.NumberOfPages);
        for (int page = 1; page <= 2; page++) Assert.Contains($"PAGE{page + 4}/2", pdf.GetPage(page).Text);
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, true, false)]
    [InlineData(true, false, false)]
    [InlineData(true, true, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, true)]
    [InlineData(true, false, true)]
    [InlineData(true, true, true)]
    public void RunningHeaderFooterSectionCountsAreIndependentOfVisibleNumbering(bool footer, bool table, bool continuingSections) {
        using WordDocument document = CreateJoinedParagraphDocument();
        void AddStory(int sectionIndex, string label) {
            WordHeaderFooter story = footer ? RequireSectionFooter(document, sectionIndex, W.HeaderFooterValues.Default)
                : RequireSectionHeader(document, sectionIndex, W.HeaderFooterValues.Default);
            WordParagraph paragraph = table
                ? CreateRunningStoryTable(story, label, 24, WordTextDirection.LeftToRightTopToBottom).Rows[0].Cells[0].Paragraphs[0]
                : story.AddParagraph(label);
            foreach (string field in new[] { "PAGE", "SECTIONPAGES", "NUMPAGES" }) {
                paragraph.Edit(p => p.Append(new W.Run(new W.Text("/")),
                    new W.SimpleField(new W.Run(new W.Text("999"))) { Instruction = " " + field + " " }));
            }
        }
        if (!continuingSections) document.Sections[0].AddPageNumbering(5, WordNumberFormat.Decimal);
        AddStory(0, "First");
        document.AddParagraph("BODY"); document.AddParagraph().AddBreak(WordBreakType.Page); document.AddParagraph("BODY");
        if (continuingSections) {
            WordSection second = document.AddSection();
            AddStory(1, "Second");
            second.AddParagraph("BODY"); document.AddParagraph().AddBreak(WordBreakType.Page); second.AddParagraph("BODY");
        }
        Assert.Empty(document.ValidateDocument());
        using var pdf = OpenJoinedParagraphPdf(document);
        Assert.Equal(continuingSections ? 4 : 2, pdf.NumberOfPages);
        for (int page = 1; page <= pdf.NumberOfPages; page++) {
            string label = page <= 2 ? "First" : "Second";
            int visible = continuingSections ? page : page + 4;
            Assert.Contains($"{label}/{visible}/2/{pdf.NumberOfPages}", pdf.GetPage(page).Text);
            Assert.DoesNotContain("999", pdf.GetPage(page).Text);
        }
    }
}
