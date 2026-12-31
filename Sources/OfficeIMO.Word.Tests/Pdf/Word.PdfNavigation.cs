using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_OutlineFollowsTheOutlineLevelsOfTheText() {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        WordPartXml.EditStyles(source, styles => styles.Append(
            new W.Style(new W.StyleName { Val = "Chapter" }, new W.StyleParagraphProperties(new W.OutlineLevel { Val = 0 })) { Type = W.StyleValues.Paragraph, StyleId = "Chapter" },
            new W.Style(new W.StyleName { Val = "Part of chapter" }, new W.BasedOn { Val = "Chapter" }) { Type = W.StyleValues.Paragraph, StyleId = "Part" }));
        source.AddParagraph("Styled chapter").Edit(p => p.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Chapter" }));
        source.AddParagraph("Direct level").OutlineLevel = 1;
        source.AddParagraph("Inherited level").Edit(p => p.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Part" }));
        WordParagraph body = source.AddParagraph("Part shown as body text");
        body.Edit(p => p.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Part" }));
        body.OutlineLevel = 9;
        source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("Heading in a cell").Style = WordParagraphStyle.Heading2;
        WordParagraph split = source.AddParagraph("Before the break");
        split.Style = WordParagraphStyle.Heading1;
        split.Edit(p => p.Append(new W.Run(new W.Break { Type = W.BreakValues.Page }), new W.Run(new W.Text("and after it"))));
        source.AddList(WordListStyle.Headings111).AddItem("Numbered").Style = WordParagraphStyle.Heading1;

        PdfDocumentInfo info = PdfInspector.Inspect(ReloadToPdf(source));

        Assert.Equal(new[] {
            "Styled chapter [Direct level]", "Inherited level", "Before the break and after it", "1 Numbered"
        }, info.Bookmarks.Select(Describe));
        Assert.Equal(new int?[] { 1, 1, 1, 2 }, info.Bookmarks.Select(item => item.PageNumber));

        static string Describe(PdfBookmarkItem item) => item.Title +
            (item.Children.Count == 0 ? string.Empty : " [" + string.Join(", ", item.Children.Select(Describe)) + "]");
    }

    [Theory]
    [InlineData("table")]
    [InlineData("textbox")]
    [InlineData("header")]
    [InlineData("footer")]
    public void SaveAsPdf_LinksReachBookmarksOutsideTheBodyText(string owner) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        source.AddParagraph(string.Empty).AddBookmarkLink("OPEN", "Target");
        source.AddPageBreak();
        WordParagraph target = owner switch {
            "table" => source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("TARGET"),
            "textbox" => source.AddParagraph(string.Empty).AddTextBox("TARGET", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText }).Paragraphs[0],
            "header" => source.PageSetup.Header.AddParagraph("TARGET"),
            _ => source.PageSetup.Footer.AddParagraph("TARGET")
        };
        target.AddBookmark("Target");

        byte[] bytes = ReloadToPdf(source);

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        Assert.Equal("Target", Assert.Single(info.LinkAnnotations).DestinationName);
        PdfNamedDestination destination = Assert.Single(info.NamedDestinations, item => item.Name == "Target");
        // A header is on every page; the link goes to the first one.
        Assert.Equal(owner is "header" or "footer" ? 1 : 2, destination.PageNumber);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        double baseline = FindRichNoteToken(pdf.GetPage(destination.PageNumber!.Value).Letters.ToArray(), "TARGET")[0].StartBaseLine.Y;
        Assert.InRange(destination.DestinationTop!.Value - baseline, 5D, 20D);
    }

    [Theory]
    [InlineData(@" TOC \o ""1-9"" \h \z \u ", "1 Numbered 2|1.1 Nested in a cell 2|Cell level 2|Own level 2|Chapter style 2|In a box 2")]
    [InlineData(@" TOC \o ""1-1"" \h ", "1 Numbered 2|Chapter style 2|In a box 2")]
    [InlineData(@" TOC \h \t ""Appendix,4"" ", "Named style 2")]
    [InlineData(@" TOC \h \c ""Figure"" ", "")]
    public void SaveAsPdf_GeneratedContentsFollowTheSwitchesOfTheField(string instruction, string expected) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        WordPartXml.EditStyles(source, styles => styles.Append(
            new W.Style(new W.StyleName { Val = "Chapter" }, new W.StyleParagraphProperties(new W.OutlineLevel { Val = 0 })) { Type = W.StyleValues.Paragraph, StyleId = "Chapter" },
            new W.Style(new W.StyleName { Val = "Appendix" }) { Type = W.StyleValues.Paragraph, StyleId = "Annex" }));
        source.AddTableOfContents().TextNoContent = "Stored text";
        source.AddPageBreak();
        WordParagraph numbered = source.AddList(WordListStyle.Headings111).AddItem("Numbered");
        numbered.Style = WordParagraphStyle.Heading1;
        int listId = 0;
        numbered.Edit(p => listId = p.ParagraphProperties!.NumberingProperties!.NumberingId!.Val!.Value);
        WordTableCell cell = source.AddTable(1, 1).Rows[0].Cells[0];
        cell.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("Nested in a cell").Edit(p => p.ParagraphProperties = new W.ParagraphProperties(
            new W.ParagraphStyleId { Val = "Heading2" }, new W.NumberingProperties(new W.NumberingLevelReference { Val = 1 }, new W.NumberingId { Val = listId })));
        cell.Paragraphs[0].Text("Cell level").OutlineLevel = 2;
        source.AddParagraph("Own level").OutlineLevel = 1;
        source.AddParagraph("Chapter style").Edit(p => p.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Chapter" }));
        source.AddParagraph("Named style").Edit(p => p.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = "Annex" }));
        source.AddParagraph("A title").Style = WordParagraphStyle.Title;
        WordParagraph hidden = source.AddParagraph("Hidden heading");
        hidden.Style = WordParagraphStyle.Heading1;
        hidden.Hidden = true;
        source.AddParagraph("Anchor").AddTextBox("In a box", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText }).Paragraphs[0].Style = WordParagraphStyle.Heading1;
        source.PageSetup.Header.AddParagraph("Header heading").Style = WordParagraphStyle.Heading1;
        SetContentsInstruction(source, instruction);

        byte[] bytes = ReloadToPdf(source);

        PdfDocumentInfo info = PdfInspector.Inspect(bytes);
        PdfLinkAnnotation[] links = info.LinkAnnotations.Where(link => link.DestinationName != null).ToArray();
        Assert.Equal(expected, string.Join("|", links.Select(link => link.Contents!.Replace("Table of contents: ", string.Empty) + " " +
            Assert.Single(info.NamedDestinations, item => item.Name == link.DestinationName).PageNumber)));
    }

    [Fact]
    public void SaveAsPdf_GeneratedContentsKeepAHeadingThatIsNotDrawn() {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        source.AddTableOfContents();
        source.AddPageBreak();
        WordTextBox box = source.AddParagraph("Anchor").AddTextBox("First line", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
        for (int line = 0; line < 5; line++) box.Paragraphs[0].AddParagraphAfterSelf().Text = "More text";
        WordParagraph cut = box.Paragraphs.Last().AddParagraphAfterSelf();
        cut.Text = "Cut off";
        cut.Style = WordParagraphStyle.Heading1;
        // A box that keeps its height cuts off the text below it.
        box.AutoFit = WordTextBoxAutoFitType.NoAutoFit;
        box.Height = global::OfficeIMO.OfficeLength.Points(20);

        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        using var stream = new MemoryStream();
        var result = document.SaveAsPdf(stream, FootnoteDiagnosticOptions());
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(stream.ToArray());
        Assert.Equal(new[] { "Cut off" }, ReadContentsLines(pdf));
        Assert.Contains(result.Diagnostics, item => item.Code == "native-bookmark-target-unprojected");
    }

    [Theory]
    [InlineData(@" TOC \o ""1-2"" \h ", "1 First 2|1.1 Second 2")]
    [InlineData(@" TOC \o ""1-2"" \h \n 2-2 ", "1 First 2|1.1 Second")]
    [InlineData(@" TOC \o ""1-2"" \h \p "" - "" ", "1 First - 2|1.1 Second - 2")]
    public void SaveAsPdf_GeneratedContentsPlaceNumbersByTheField(string instruction, string expected) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        source.AddTableOfContents();
        source.AddPageBreak();
        WordList list = source.AddList(WordListStyle.Headings111);
        list.AddItem("First").Style = WordParagraphStyle.Heading1;
        list.AddItem("Second", 1).Style = WordParagraphStyle.Heading2;
        SetContentsInstruction(source, instruction);

        byte[] bytes = ReloadToPdf(source);

        Assert.Equal(2, PdfInspector.Inspect(bytes).LinkAnnotations.Count(link => link.DestinationName != null));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        UglyToad.PdfPig.Content.Letter[] letters = pdf.GetPage(1).Letters.ToArray();
        Assert.Equal(expected, string.Join("|", ReadContentsLines(pdf)));
        double number = letters.First(letter => letter.Value == "1").StartBaseLine.X, size = letters.First(letter => letter.Value == "1").PointSize;
        // Word puts the title at twice the font size, or at the first multiple of 12 points beyond it that leaves room.
        Assert.Equal(number + 2 * size, FindRichNoteToken(letters, "First")[0].StartBaseLine.X, 1);
        Assert.Equal(number + 48D, FindRichNoteToken(letters, "Second")[0].StartBaseLine.X, 1);
    }

    [Theory]
    [InlineData(WordPdfMarkupView.Final)]
    [InlineData(WordPdfMarkupView.Inline)]
    public void SaveAsPdf_GeneratedContentsLeaveOutDeletedText(WordPdfMarkupView view) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        source.AddTableOfContents();
        const string field = "<w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:name w:val=\"Region\"/><w:enabled/><w:ddList><w:result w:val=\"1\"/>" +
            "<w:listEntry w:val=\"Asia\"/><w:listEntry w:val=\"Europe\"/></w:ddList></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMDROPDOWN </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        const string open = "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">";
        WordPartXml.EditDocument(source, markup => {
            W.SectionProperties? last = markup.Body!.Elements<W.SectionProperties>().LastOrDefault();
            foreach (W.Paragraph paragraph in new[] {
                new W.Paragraph(open + "<w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t xml:space=\"preserve\">Region: </w:t></w:r><w:del w:id=\"901\" w:author=\"Editor\"><w:r><w:delText>old </w:delText></w:r></w:del>" + field + "</w:p>"),
                new W.Paragraph(open + "<w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:del w:id=\"902\" w:author=\"Editor\"><w:r><w:delText>Deleted heading</w:delText></w:r></w:del></w:p>"),
                new W.Paragraph(open + "<w:r><w:t>Text</w:t></w:r><w:del w:id=\"900\" w:author=\"Editor\"><w:fldSimple w:instr=\" TC &quot;Deleted entry&quot; \"/></w:del>" +
                    "<w:fldSimple w:instr=\" TC &quot;Kept entry&quot; \"/></w:p>") }) {
                if (last == null) markup.Body.Append(paragraph);
                else last.InsertBeforeSelf(paragraph);
            }
        });
        SetContentsInstruction(source, @" TOC \o ""1-3"" \f \h ");

        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        WordPdfExportOptions options = FootnoteDiagnosticOptions();
        options.Markup = view;
        PdfDocumentInfo info = PdfInspector.Inspect(document.ToPdf(options).ToBytes());

        Assert.Equal("Region: Europe|Kept entry", string.Join("|", info.LinkAnnotations.Where(link => link.DestinationName != null)
            .Select(link => link.Contents!.Replace("Table of contents: ", string.Empty))));
    }

    [Fact]
    public void SaveAsPdf_GeneratedContentsListEachMarkedEntryOnceAtItsPlace() {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        source.AddTableOfContents();
        source.AddPageBreak();
        source.AddParagraph("Text").Edit(p => p.Append(
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }), new W.Run(new W.FieldCode(" TC \"Alpha\" ")),
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }), new W.SimpleField { Instruction = " TC \"Beta\" \\n " }));
        source.AddParagraph("Anchor").AddTextBox("Text", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText }).Paragraphs[0]
            .Edit(p => p.Append(new W.SimpleField { Instruction = " TC \"Boxed\" " }));
        WordParagraph hidden = source.AddParagraph("Hidden heading");
        hidden.Style = WordParagraphStyle.Heading1;
        hidden.Hidden = true;
        hidden.Edit(p => p.Append(new W.SimpleField { Instruction = " TC \"Unseen\" " }));
        source.AddParagraph("Text").Edit(p => p.Append(new W.SimpleField { Instruction = " TC \"Contents type\" \\f C " }, new W.SimpleField { Instruction = " TC \"Other type\" \\f A " }));
        SetContentsInstruction(source, @" TOC \f \h ");

        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(FootnoteDiagnosticOptions()).ToBytes());

        Assert.Equal(new[] { "Alpha 2", "Beta", "Boxed 2", "Unseen 2", "Contents type 2" }, ReadContentsLines(pdf));
    }

    [Theory]
    [InlineData("Heading1")]
    [InlineData("Annex")]
    public void SaveAsPdf_GeneratedContentsDoNotTakeTheNameOfABookmark(string style) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        WordPartXml.EditStyles(source, styles => styles.Append(new W.Style(new W.StyleName { Val = "Appendix" }) { Type = W.StyleValues.Paragraph, StyleId = "Annex" }));
        source.AddTableOfContents();
        source.AddParagraph(string.Empty).AddBookmarkLink("OPEN", "officeimo-heading-alpha");
        source.AddPageBreak();
        source.AddParagraph("Alpha").Edit(p => p.ParagraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = style }));
        source.AddPageBreak();
        source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("TARGET").AddBookmark("officeimo-heading-alpha");
        SetContentsInstruction(source, @" TOC \o ""1-1"" \t ""Appendix,1"" \h ");

        PdfDocumentInfo info = PdfInspector.Inspect(ReloadToPdf(source));

        Assert.Equal(new int?[] { 2, 3 }, info.LinkAnnotations.Select(link => Assert.Single(info.NamedDestinations, item => item.Name == link.DestinationName).PageNumber));
    }

    // The lines of the first page below the title of the table. The dots that lead to the page number are not part of the text.
    private static IEnumerable<string> ReadContentsLines(UglyToad.PdfPig.PdfDocument pdf) => pdf.GetPage(1).GetWords().GroupBy(word => Math.Round(word.Letters[0].StartBaseLine.Y))
        .OrderByDescending(line => line.Key).Skip(1).Select(line => string.Join(" ", line.OrderBy(word => word.BoundingBox.Left)
            .Select(word => word.Text.Trim('.')).Where(text => text.Length > 0)));

    private static void SetContentsInstruction(WordDocument source, string instruction) => WordPartXml.EditDocument(source, markup => {
        foreach (W.SimpleField field in markup.Descendants<W.SimpleField>().Where(field => field.Instruction!.Value!.Contains("TOC"))) field.Instruction = instruction;
        foreach (W.FieldCode code in markup.Descendants<W.FieldCode>().Where(code => code.Text.Contains("TOC"))) code.Text = instruction;
    });

    private static byte[] ReloadToPdf(WordDocument source) {
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());
        byte[] bytes = result.ToBytes();
        Assert.DoesNotContain(result.Warnings, item => item.Code.StartsWith("native-bookmark-target", StringComparison.Ordinal));
        return bytes;
    }
}
