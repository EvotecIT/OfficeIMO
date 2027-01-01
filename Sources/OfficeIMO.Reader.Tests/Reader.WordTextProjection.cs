using System.Text.RegularExpressions;
using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Word;
using OfficeIMO.Word;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public sealed class ReaderWordTextProjectionTests {
    private const string StreamedCapability = "officeimo.reader.word.streamed-text";

    // A text box streams too: its text is read inline as the model reads it.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TextProjectionReturnsOnlyTextChunksWithTheTextOfTheLeanRead(bool withTextBox) {
        byte[] package = CreateDocument(withTextBox);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        OfficeDocumentReadResult lean = reader.ReadDocument(package, "report.docx",
            new ReaderOptions { Projection = ReaderProjection.TextAndMetadata });
        OfficeDocumentReadResult text = reader.ReadDocument(package, "report.docx",
            new ReaderOptions { Projection = ReaderProjection.Text });

        Assert.NotEmpty(lean.Tables);
        Assert.Equal(lean.GetText(), text.GetText());
        Assert.NotEmpty(text.Chunks);
        Assert.All(text.Chunks, chunk => {
            Assert.False(string.IsNullOrEmpty(chunk.Text));
            Assert.Null(chunk.Tables);
            Assert.Null(chunk.Markdown);
        });
        Assert.Empty(text.Blocks);
        Assert.Empty(text.Tables);
        Assert.Empty(text.Pages);
        Assert.Empty(text.Links);
        Assert.Empty(text.Metadata);
        Assert.Null(text.Markdown);
        Assert.Contains("officeimo.reader.projection.text", text.CapabilitiesUsed);
        Assert.Contains(StreamedCapability, text.CapabilitiesUsed);
        Assert.Equal(withTextBox, text.GetText().Contains("Boxed note"));
        Assert.DoesNotContain(StreamedCapability, lean.CapabilitiesUsed);
    }

    [Fact]
    public void ThePictureOfAnInlinePictureControlIsInTheMarkdown() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-reader-picture-control-" + Guid.NewGuid().ToString("N") + ".png");
        File.WriteAllBytes(path, OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.FromRgb(12, 34, 56))));
        try {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Logo: ").AddPictureControl(path, tag: "Logo");

            OfficeDocumentReadResult result = document.ReadDocument();

            Assert.Matches(@"^Logo: +!\[", Assert.Single(result.Chunks).Markdown);
            Assert.Single(result.Assets);
        } finally {
            File.Delete(path);
        }
    }

    // One graphic per document: the streamed pass leaves the whole document to the model when it meets one.
    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.ColumnClustered, true)]
    // Word 2016 charts sit in a compatibility choice with an empty fallback.
    [InlineData(OfficeChartType.Waterfall)]
    [InlineData(null)]
    [InlineData(null, true)]
    public void ChartAndSmartArtWordsAreInEveryProjection(OfficeChartType? chart, bool strict = false) {
        using var saved = new MemoryStream();
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("Body");
            if (chart is { } type) {
                document.AddChart(type, new OfficeChartData(new[] { "North", "South" }, new[] { new OfficeSeries("Orders", new double[] { 10, 20 }) }),
                    new WordChartOptions { Title = "Sales" });
            } else {
                document.AddSmartArt(WordSmartArtType.BasicProcess).SetNodeText(0, "Plan");
            }
            document.Save(saved);
        }
        if (strict) SaveAsStrict(saved);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        foreach (ReaderProjection projection in new[] { ReaderProjection.Full, ReaderProjection.TextAndMetadata, ReaderProjection.Text }) {
            string[] chunks = reader.ReadDocument(saved.ToArray(), "report.docx", new ReaderOptions { Projection = projection }).Chunks.Select(chunk => chunk.Text).ToArray();

            Assert.Equal(new[] { "Body", chart == null ? "Plan" : "Sales\nSeries: Orders\nCategories: North; South" }, chunks);
        }
    }

    // Strict files spell the namespaces, relationship types and graphic kinds differently.
    private static void SaveAsStrict(MemoryStream package) {
        using var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true);
        foreach (ZipArchiveEntry entry in archive.Entries.Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal) || entry.FullName.EndsWith(".rels", StringComparison.Ordinal)).ToArray()) {
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            xml = Regex.Replace(xml, "http://schemas\\.openxmlformats\\.org/(wordprocessingml|drawingml|officeDocument)/2006/(main|chart|diagram|wordprocessingDrawing|relationships)",
                "http://purl.oclc.org/ooxml/$1/$2");
            using Stream target = entry.Open();
            target.SetLength(0);
            using var writer = new StreamWriter(target);
            writer.Write(xml);
        }
    }

    // Table shapes whose streamed text must still match the model: a grid wider than every row, a grid with no
    // rows, and a header row whose revised properties record it as an ordinary row.
    [Theory]
    [InlineData("<w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>"
        + "<w:tr><w:tc><w:p><w:r><w:t>North</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>1,200</w:t></w:r></w:p></w:tc></w:tr>", true)]
    [InlineData("<w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>", true)]
    [InlineData("<w:tblGrid><w:gridCol/></w:tblGrid>"
        + "<w:tr><w:trPr><w:tblHeader/><w:trPrChange w:id=\"1\" w:author=\"A\"><w:trPr><w:tblHeader w:val=\"false\"/></w:trPr></w:trPrChange></w:trPr>"
        + "<w:tc><w:p><w:r><w:t>Region</w:t></w:r></w:p></w:tc></w:tr>"
        + "<w:tr><w:tc><w:p><w:r><w:t>North</w:t></w:r></w:p></w:tc></w:tr>", false)]
    public void TextProjectionMatchesTheLeanReadForTableShapes(string tableContent, bool streams) {
        byte[] package = CreateTableDocument(tableContent);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        OfficeDocumentReadResult lean = reader.ReadDocument(package, "table.docx",
            new ReaderOptions { Projection = ReaderProjection.TextAndMetadata, MaxTableRows = 1 });
        OfficeDocumentReadResult text = reader.ReadDocument(package, "table.docx",
            new ReaderOptions { Projection = ReaderProjection.Text, MaxTableRows = 1 });

        Assert.Equal(lean.GetText(), text.GetText());
        Assert.Equal(streams, text.CapabilitiesUsed.Contains(StreamedCapability));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TableNotesFollowTheRowLimit(bool headerRow) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(3, 1);
        for (int row = 0; row < 3; row++) table.Rows[row].Cells[0].Paragraphs[0].SetText("Row").AddFootnote("Note" + row);
        table.Rows[0].RepeatHeaderRow = headerRow;

        OfficeDocumentReadResult result = document.ReadDocument(options: new ReaderOptions { MaxTableRows = 1 });

        string markdown = Assert.Single(result.Chunks, chunk => chunk.Tables?.Count > 0).Markdown!;
        Assert.Contains("Note0", markdown);
        Assert.Equal(headerRow, markdown.Contains("Note1"));
        Assert.DoesNotContain("Note2", markdown);
    }

    [Theory]
    [InlineData(ReaderProjection.Full)]
    [InlineData(ReaderProjection.TextAndMetadata)]
    [InlineData(ReaderProjection.Text)]
    public void MergedAndOffsetWordCellsKeepTheirAuthoredGridColumns(ReaderProjection projection) {
        byte[] package = CreateTableDocument(
            "<w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>"
            + "<w:tr><w:trPr><w:tblHeader/></w:trPr>"
            + "<w:tc><w:p><w:r><w:t>Region</w:t></w:r></w:p></w:tc>"
            + "<w:tc><w:p><w:r><w:t>Category</w:t></w:r></w:p></w:tc>"
            + "<w:tc><w:p><w:r><w:t>Amount</w:t></w:r></w:p></w:tc></w:tr>"
            + "<w:tr><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr><w:p><w:r><w:t>North</w:t></w:r></w:p></w:tc>"
            + "<w:tc><w:p><w:r><w:t>124</w:t></w:r></w:p></w:tc></w:tr>"
            + "<w:tr><w:trPr><w:gridBefore w:val=\"1\"/></w:trPr><w:tc><w:p><w:r><w:t>Unallocated</w:t></w:r></w:p></w:tc>"
            + "<w:tc><w:p><w:r><w:t>52</w:t></w:r></w:p></w:tc></w:tr>"
            + "<w:tr><w:trPr><w:gridAfter w:val=\"1\"/></w:trPr>"
            + "<w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr><w:p><w:r><w:t>Shared region</w:t></w:r></w:p></w:tc>"
            + "<w:tc><w:p><w:r><w:t>First category</w:t></w:r></w:p></w:tc></w:tr>"
            + "<w:tr><w:trPr><w:gridAfter w:val=\"1\"/></w:trPr>"
            + "<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>"
            + "<w:tc><w:p><w:r><w:t>Second category</w:t></w:r></w:p></w:tc></w:tr>");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(package, "financial-table.docx",
            new ReaderOptions { Projection = projection });

        OfficeDocumentDiagnostic diagnostic = Assert.Single(result.Diagnostics, item => item.Code == "word-table-structure-flattened");
        Assert.Equal("true", diagnostic.Attributes["horizontalSpans"]);
        Assert.Equal("true", diagnostic.Attributes["verticalSpans"]);
        if (projection == ReaderProjection.Text) {
            Assert.Contains("North\t\t124", result.GetText());
            Assert.Contains("\tUnallocated\t52", result.GetText());
            Assert.Contains("\tSecond category", result.GetText());
            return;
        }

        ReaderTable table = Assert.Single(result.Tables);
        Assert.Equal(table.Location!.BlockAnchor, diagnostic.Location!.BlockAnchor);
        Assert.Equal(new[] { "Region", "Category", "Amount" }, table.Columns);
        Assert.Collection(table.Rows,
            row => Assert.Equal(new[] { "North", "", "124" }, row),
            row => Assert.Equal(new[] { "", "Unallocated", "52" }, row),
            row => Assert.Equal(new[] { "Shared region", "First category", "" }, row),
            row => Assert.Equal(new[] { "", "Second category", "" }, row));
    }

    [Theory]
    [InlineData(ReaderProjection.Full)]
    [InlineData(ReaderProjection.TextAndMetadata)]
    [InlineData(ReaderProjection.Text)]
    public void NestedWordTablesKeepCellTextInAuthoredOrder(ReaderProjection projection) {
        byte[] package = CreateTableDocument(
            "<w:tr><w:tc><w:p><w:r><w:t>Start of cell</w:t></w:r></w:p>"
            + "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Part 17</w:t></w:r></w:p></w:tc>"
            + "<w:tc><w:p><w:r><w:t>In stock</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
            + "<w:p><w:r><w:t>End of cell</w:t></w:r></w:p></w:tc></w:tr>");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(package, "order.docx",
            new ReaderOptions { Projection = projection });

        const string orderedText = "Start of cell Part 17 | In stock End of cell";
        string text = result.GetText();
        int match = text.IndexOf(orderedText, StringComparison.Ordinal);
        Assert.True(match >= 0);
        Assert.Equal(match, text.LastIndexOf(orderedText, StringComparison.Ordinal));
        OfficeDocumentDiagnostic diagnostic = Assert.Single(result.Diagnostics, item => item.Code == "word-table-structure-flattened");
        Assert.Equal("true", diagnostic.Attributes["nestedTables"]);
        if (projection != ReaderProjection.Text) {
            Assert.Equal(orderedText, Assert.Single(Assert.Single(Assert.Single(result.Tables).Rows)));
        }
    }

    [Fact]
    public void NestedHeaderTableReportsFlatteningAtItsCanonicalAnchor() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.AddParagraph("Body");
            WordTable header = document.PageSetup.Header.AddTable(1, 1);
            WordTable nested = header.Rows[0].Cells[0].AddTable(1, 1);
            nested.Rows[0].Cells[0].Paragraphs[0].Text = "Report appendix";
            document.Save();
        }
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(stream.ToArray(), "header-table.docx",
            new ReaderOptions { Projection = ReaderProjection.TextAndMetadata });

        ReaderTable headerTable = Assert.Single(result.Tables,
            table => table.Location?.BlockAnchor?.Contains("-header-default-", StringComparison.Ordinal) == true);
        OfficeDocumentDiagnostic warning = Assert.Single(result.Diagnostics,
            diagnostic => diagnostic.Code == "word-table-structure-flattened"
                && diagnostic.Location?.BlockAnchor == headerTable.Location!.BlockAnchor);
        Assert.Equal("true", warning.Attributes["nestedTables"]);
        Assert.Equal(headerTable.Location!.TableIndex, warning.Location!.TableIndex);
        Assert.Contains("Report appendix", Assert.Single(Assert.Single(headerTable.Rows)));
    }

    [Fact]
    public void WordHeadingsUseInheritedOutlineLevelsForBlocksAndChunks() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.AddParagraph("Operations").Style(WordParagraphStyle.Heading1);
            document.AddParagraph("Monthly review").StyleId("ReportSection");
            document.AddParagraph("First review item");
            document.Save();
        }
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            W.Styles styles = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
            styles.Append(
                new W.Style(new W.StyleName { Val = "Section Base" },
                    new W.StyleParagraphProperties(new W.OutlineLevel { Val = 1 })) { StyleId = "SectionBase", Type = W.StyleValues.Paragraph },
                new W.Style(new W.StyleName { Val = "Report Section" },
                    new W.BasedOn { Val = "SectionBase" }) { StyleId = "ReportSection", Type = W.StyleValues.Paragraph });
        }
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(stream.ToArray(), "headings.docx");

        OfficeDocumentBlock heading = Assert.Single(result.Blocks, block => block.Text == "Monthly review");
        Assert.Equal("heading", heading.Kind);
        Assert.Equal(2, heading.Level);
        Assert.Equal("Operations > Monthly review", heading.Location.HeadingPath);
        ReaderChunk headingChunk = Assert.Single(result.Chunks, chunk => chunk.Text == "Monthly review");
        Assert.Equal("## Monthly review", headingChunk.Markdown);
        Assert.Equal(heading.Location.HeadingPath, headingChunk.Location.HeadingPath);
        Assert.Equal(heading.Location.HeadingPath, Assert.Single(result.Chunks, chunk => chunk.Text == "First review item").Location.HeadingPath);
    }

    [Theory]
    [InlineData(ReaderProjection.Full)]
    [InlineData(ReaderProjection.TextAndMetadata)]
    public void WordBodyHeadingHierarchyCrossesPhysicalSectionsAndKeepsRunningStoriesSeparate(ReaderProjection projection) {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.AddParagraph("Maintenance").Style(WordParagraphStyle.Heading1);
            document.PageSetup.Header.AddParagraph("Status legend").Style(WordParagraphStyle.Heading2);
            document.PageSetup.Footer.AddParagraph("Reporting period").Style(WordParagraphStyle.Heading2);
            WordSection landscape = document.AddSection();
            landscape.PageSetup.Orientation = OfficePageOrientation.Landscape;
            document.AddParagraph("Checks continue here");
            document.AddParagraph("Filter checks").Style(WordParagraphStyle.Heading2);
            WordTable table = document.AddTable(1, 1);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Check differential pressure";
            document.Save();
        }
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(stream.ToArray(), "maintenance.docx",
            new ReaderOptions { Projection = projection });

        OfficeDocumentBlock continued = Assert.Single(result.Blocks, block => block.Text == "Checks continue here");
        Assert.StartsWith("word-section-0002-", continued.Location.BlockAnchor);
        Assert.Equal("Maintenance", continued.Location.HeadingPath);
        Assert.Equal("Maintenance", Assert.Single(result.Chunks, chunk => chunk.Text == continued.Text).Location.HeadingPath);

        const string expectedChildPath = "Maintenance > Filter checks";
        OfficeDocumentBlock childHeading = Assert.Single(result.Blocks, block => block.Text == "Filter checks");
        Assert.Equal(expectedChildPath, childHeading.Location.HeadingPath);
        Assert.Equal(expectedChildPath, Assert.Single(result.Chunks, chunk => chunk.Text == childHeading.Text).Location.HeadingPath);
        Assert.Equal(expectedChildPath, Assert.Single(result.Tables).Location!.HeadingPath);
        Assert.Equal(expectedChildPath, Assert.Single(result.Chunks, chunk => chunk.Tables?.Count > 0).Location.HeadingPath);

        foreach (string title in new[] { "Status legend", "Reporting period" }) {
            OfficeDocumentBlock[] storyHeadings = result.Blocks.Where(block => block.Text == title).ToArray();
            Assert.NotEmpty(storyHeadings);
            Assert.All(storyHeadings, block => Assert.Equal(title, block.Location.HeadingPath));
        }
    }

    [Theory]
    [InlineData("<w:p><w:r><w:t>before<!-- note -->after</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:t xml:space=\"preserve\">before <?pi x?>after</w:t></w:r></w:p>")]
    [InlineData("<w:p><w:r><w:t xml:space=\"preserve\">Outer </w:t></w:r><w:sdt><w:sdtContent><w:r><w:t>kept</w:t></w:r>"
        + "<w:sdt><w:sdtPr><w14:checkbox/></w:sdtPr><w:sdtContent><w:r><w:t>box</w:t></w:r></w:sdtContent></w:sdt></w:sdtContent></w:sdt></w:p>")]
    [InlineData("<w:p><w:sdt><w:sdtPr><w14:checkbox/></w:sdtPr><w:sdtContent><w:r><w:t>box</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t>after</w:t></w:r></w:p>")]
    // A check box that starts in a hidden comment mark shows no state, so its result stays.
    [InlineData("<w:p><w:r><w:t>X</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:commentReference w:id=\"0\"/><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:checkBox><w:checked/></w:checkBox></w:ffData></w:fldChar></w:r>"
        + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>AB</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>")]
    // The text box of a hidden comment mark adds nothing, so the line break after "X" is the paragraph's own.
    [InlineData("<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:commentReference w:id=\"0\"/><w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>A</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>"
        + "<w:r><w:t>X</w:t><w:br/></w:r></w:p><w:p><w:r><w:t>next</w:t></w:r></w:p>")]
    public void TextProjectionMatchesTheLeanReadForParagraphMarkup(string paragraph) {
        byte[] package = CreateDocumentWithParagraph(paragraph);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        OfficeDocumentReadResult lean = reader.ReadDocument(package, "markup.docx", new ReaderOptions { Projection = ReaderProjection.TextAndMetadata });
        OfficeDocumentReadResult text = reader.ReadDocument(package, "markup.docx", new ReaderOptions { Projection = ReaderProjection.Text });

        Assert.Equal(lean.GetText(), text.GetText());
        Assert.Contains(StreamedCapability, text.CapabilitiesUsed);
    }

    // What a paragraph shows beside its plain text: check boxes, symbols, and the words of text boxes and grouped shapes.
    // "|" stands for a line break. Every projection reads the same.
    [Theory]
    [InlineData("<w:p>" + TickedBox + "<w:r><w:t xml:space=\"preserve\"> Agree</w:t></w:r></w:p>", "\u2612 Agree")]
    [InlineData("<w:p><w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val=\"0\"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>\u2610</w:t></w:r></w:sdtContent></w:sdt>"
        + "<w:r><w:t xml:space=\"preserve\"> Agree</w:t></w:r></w:p>", "\u2610 Agree")]
    [InlineData("<w:p>" + FormBoxStart + "<w:default w:val=\"0\"/><w:checked/>" + FormBoxEnd + "<w:r><w:t xml:space=\"preserve\"> Agree</w:t></w:r></w:p>", "\u2612 Agree")]
    [InlineData("<w:p>" + FormBoxStart + "<w:default w:val=\"1\"/><w:checked w:val=\"0\"/>" + FormBoxEnd + "<w:r><w:t xml:space=\"preserve\"> Agree</w:t></w:r></w:p>", "\u2610 Agree")]
    [InlineData("<w:p><w:r><w:t xml:space=\"preserve\">Dose 5 </w:t><w:sym w:font=\"Symbol\" w:char=\"F06D\"/><w:t>g</w:t></w:r></w:p>", "Dose 5 \u03BCg")]
    [InlineData("<w:p><w:r><w:t xml:space=\"preserve\">Call </w:t><w:sym w:font=\"Wingdings 3\" w:char=\"F027\"/></w:r></w:p>", "Call [Wingdings 3 F027]")]
    [InlineData("<w:p><w:r><w:t>Body text</w:t></w:r><w:r><w:pict><v:shape><v:textbox><w:txbxContent>"
        + "<w:p>" + TickedBox + "<w:r><w:t>Invoice number</w:t></w:r></w:p><w:p><w:r><w:t>12345</w:t></w:r></w:p>"
        + "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Total</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>99</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>"
        + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r><w:r><w:t>after</w:t></w:r></w:p>", "Body text|\u2612Invoice number|12345|Total|99|after")]
    [InlineData("<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:pict><v:group><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>First</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape>"
        + "<v:group><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>Second</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></v:group></v:group></w:pict></w:r></w:p>", "Body|First|Second")]
    [InlineData("<w:p><w:r><w:t>Body</w:t></w:r><w:r><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">"
        + "<mc:Choice Requires=\"wpg\"><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"100\" cy=\"100\"/><wp:docPr id=\"7\" name=\"Group\"/>"
        + "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:wgp><wpg:grpSp><wps:wsp><wps:txbx><w:txbxContent>"
        + "<w:p><w:r><w:t>Grouped</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></wpg:grpSp></wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>"
        + "<mc:Fallback><w:t>Fallback</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>", "Body|Grouped")]
    // The state replaces the result the field stores; what follows the field stays, also in a text box.
    [InlineData("<w:p>" + FormBoxOpen + "<w:r><w:t>\u2610</w:t></w:r><w:r><w:t>old</w:t><w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> Agree</w:t></w:r></w:p>", "\u2612 Agree")]
    [InlineData("<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:pict><v:shape><v:textbox><w:txbxContent><w:p>" + FormBoxOpen
        + "<w:r><w:t>\u2610</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t xml:space=\"preserve\"> Agree</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>", "Body|\u2612 Agree")]
    // A field without an end keeps its text, since nothing tells where its result stops.
    [InlineData("<w:p>" + FormBoxOpen + "<w:r><w:t xml:space=\"preserve\"> Agree</w:t></w:r></w:p>", "\u2612 Agree")]
    // A drop-down form field keeps its choice beside the field, and the chosen entry replaces a result stored earlier.
    [InlineData("<w:p>" + DropDownStart + "<w:result w:val=\"1\"/><w:default w:val=\"2\"/>" + DropDownEnd + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t xml:space=\"preserve\"> pie</w:t></w:r></w:p>", "Pear pie")]
    [InlineData("<w:p>" + DropDownStart + "<w:default w:val=\"2\"/>" + DropDownEnd + "<w:r><w:t>Pear</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>", "Plum")]
    [InlineData("<w:p>" + DropDownStart + DropDownEnd + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>", "Apple")]
    // A choice that is not in the list leaves the stored result.
    [InlineData("<w:p>" + DropDownStart + "<w:result w:val=\"9\"/>" + DropDownEnd + "<w:r><w:t>Stored</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>", "Stored")]
    // Text form fields and content controls hold what they show.
    [InlineData("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:name w:val=\"T\"/><w:textInput><w:default w:val=\"Default\"/></w:textInput></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMTEXT </w:instrText></w:r>"
        + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t xml:space=\"preserve\">Typed </w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"
        + "<w:sdt><w:sdtPr><w:dropDownList w:lastValue=\"2\"><w:listItem w:displayText=\"High\" w:value=\"1\"/><w:listItem w:displayText=\"Low\" w:value=\"2\"/></w:dropDownList></w:sdtPr><w:sdtContent><w:r><w:t xml:space=\"preserve\">Low </w:t></w:r></w:sdtContent></w:sdt>"
        + "<w:sdt><w:sdtPr><w:date w:fullDate=\"2026-05-04T00:00:00Z\"><w:dateFormat w:val=\"d MMMM yyyy\"/></w:date></w:sdtPr><w:sdtContent><w:r><w:t>4 May 2026</w:t></w:r></w:sdtContent></w:sdt></w:p>", "Typed Low 4 May 2026")]
    public void EveryProjectionReadsCheckBoxesSymbolsAndShapeText(string paragraph, string expected) {
        byte[] package = CreateDocumentWithParagraph(paragraph.Replace("<w:pict>", "<w:pict xmlns:v=\"urn:schemas-microsoft-com:vml\">"));
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();
        OfficeDocumentReadResult Read(ReaderProjection projection) => reader.ReadDocument(package, "shown.docx", new ReaderOptions { Projection = projection });

        foreach (ReaderProjection projection in new[] { ReaderProjection.Full, ReaderProjection.TextAndMetadata }) {
            Assert.Equal(expected, Assert.Single(Read(projection).Blocks, block => block.Text.Length > 0).Text.Replace('\n', '|'));
        }
        // Chunks and their Markdown are built from the paragraph's runs.
        ReaderChunk chunk = Assert.Single(Read(ReaderProjection.Full).Chunks, item => item.Text.Length > 0);
        Assert.Equal(expected, chunk.Text.Replace("\r\n", "\n").Replace('\n', '|'));
        Assert.Contains(expected.Split('|').Last().Split('[')[0], chunk.Markdown, StringComparison.Ordinal);
        OfficeDocumentReadResult streamed = Read(ReaderProjection.Text);
        Assert.Equal(expected, streamed.GetText().Replace("\r\n", "\n").Replace('\n', '|'));
        Assert.Contains(StreamedCapability, streamed.CapabilitiesUsed);
    }

    private const string TickedBox = "<w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val=\"1\"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>\u2612</w:t></w:r></w:sdtContent></w:sdt>";
    private const string FormBoxStart = "<w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:name w:val=\"Agree\"/><w:enabled/><w:checkBox><w:sizeAuto/>";
    private const string DropDownStart = "<w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:name w:val=\"Fruit\"/><w:enabled/><w:ddList>";
    private const string DropDownEnd = "<w:listEntry w:val=\"Apple\"/><w:listEntry w:val=\"Pear\"/><w:listEntry w:val=\"Plum\"/></w:ddList></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMDROPDOWN </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";
    private const string FormBoxOpen = FormBoxStart + "<w:checked/></w:checkBox></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";
    private const string FormBoxEnd = "</w:checkBox></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    // A paragraph of plain runs still belongs to the field an earlier paragraph opened: instruction text stays hidden
    // and result text stays visible.
    [Theory]
    [InlineData(ReaderProjection.Full)]
    [InlineData(ReaderProjection.TextAndMetadata)]
    [InlineData(ReaderProjection.Text)]
    public void PlainParagraphsInsideAFieldFollowTheFieldTheyBelongTo(ReaderProjection projection) {
        byte[] package = CreateDocumentWithParagraph(
            "<w:p><w:r><w:t>Intro</w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r></w:p>"
            + "<w:p><w:r><w:t>Hidden instruction</w:t></w:r></w:p>"
            + "<w:p><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r></w:p>"
            + "<w:p><w:r><w:t xml:space=\"preserve\">Visible </w:t></w:r><w:r><w:t>result</w:t></w:r></w:p>"
            + "<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t>Outro</w:t></w:r></w:p>");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        string text = reader.ReadDocument(package, "field.docx", new ReaderOptions { Projection = projection }).GetText();

        Assert.Equal(new[] { "Intro", "Visible result", "Outro" }, text.Split(new[] { Environment.NewLine }, StringSplitOptions.None));
    }

    // The end of a field in a later paragraph cannot take its stored result back, so the choice is shown once.
    [Theory]
    [InlineData(DropDownStart + "<w:result w:val=\"1\"/>" + DropDownEnd, "Pear", "Pear")]
    [InlineData(DropDownStart + "<w:result w:val=\"1\"/>" + DropDownEnd, "Old", "Old")]
    [InlineData(DropDownStart + "<w:result w:val=\"1\"/>" + DropDownEnd, "", "Pear")]
    [InlineData(FormBoxOpen, "\u2610", "\u2612")]
    [InlineData(FormBoxOpen, "", "\u2612")]
    public void AFormFieldThatEndsInAnotherParagraphShowsItsChoiceOnce(string field, string stored, string expected) {
        byte[] package = CreateDocumentWithParagraph("<w:p><w:r><w:t xml:space=\"preserve\">Fruit </w:t></w:r>" + field + "<w:r><w:t>" + stored + "</w:t></w:r></w:p>"
            + "<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t>Outro</w:t></w:r></w:p>");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        foreach (ReaderProjection projection in new[] { ReaderProjection.Full, ReaderProjection.TextAndMetadata, ReaderProjection.Text }) {
            Assert.Equal("Fruit " + expected + Environment.NewLine + "Outro", reader.ReadDocument(package, "field.docx", new ReaderOptions { Projection = projection }).GetText());
        }
        Assert.Equal("Fruit " + expected, reader.ReadDocument(package, "field.docx").Chunks[0].Text);
    }

    // Replaces the paragraph that holds "Marker" with raw markup, so comments and instructions stay where they are.
    private static byte[] CreateDocumentWithParagraph(string paragraph) {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.AddParagraph("Marker");
            document.Save();
        }
        using (var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            System.IO.Compression.ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
            string xml;
            using (var readerStream = new StreamReader(entry.Open())) xml = readerStream.ReadToEnd();
            xml = System.Text.RegularExpressions.Regex.Replace(xml, "<w:p\\b(?:(?!</w:p>).)*?Marker.*?</w:p>", paragraph.Replace("$", "$$"),
                System.Text.RegularExpressions.RegexOptions.Singleline);
            if (xml.IndexOf("xmlns:w14=", StringComparison.Ordinal) < 0) {
                xml = xml.Replace("<w:document ", "<w:document xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" ");
            }
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open(), new System.Text.UTF8Encoding(false));
            writer.Write(xml);
        }
        return stream.ToArray();
    }

    // Headers, footers, fields, footnotes, revisions and inline content controls: the streamed pass reads them with
    // the model's rules, so the text matches the model read and the pass does not decline.
    [Fact]
    public void TextProjectionStreamsSectionsHeadersFieldsAndNotesLikeTheLeanRead() {
        byte[] package = CreateRichDocument();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        OfficeDocumentReadResult lean = reader.ReadDocument(package, "rich.docx",
            new ReaderOptions { Projection = ReaderProjection.TextAndMetadata });
        OfficeDocumentReadResult text = reader.ReadDocument(package, "rich.docx",
            new ReaderOptions { Projection = ReaderProjection.Text });

        Assert.Contains(StreamedCapability, text.CapabilitiesUsed);
        Assert.Equal(lean.GetText(), text.GetText());
        Assert.Contains("Running header", text.GetText());
        Assert.Contains("A footnote", text.GetText());
        Assert.DoesNotContain("PAGE", text.GetText());
        Assert.DoesNotContain("deleted", text.GetText());
        Assert.Contains("field result", text.GetText());
        Assert.DoesNotContain("DATE", text.GetText());
    }

    // A table in a later section, after a section with a header, is read once and in source order.
    [Fact]
    public void LeanReadKeepsTablesOfLaterSectionsInOrder() {
        byte[] package = CreateRichDocument();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        string text = reader.ReadDocument(package, "rich.docx",
            new ReaderOptions { Projection = ReaderProjection.TextAndMetadata }).GetText();

        int intro = text.IndexOf("Second section", StringComparison.Ordinal);
        int table = text.IndexOf("North\t1,200", StringComparison.Ordinal);
        Assert.True(intro >= 0 && table > intro, text);
        Assert.Equal(table, text.LastIndexOf("North\t1,200", StringComparison.Ordinal));
    }

    private static byte[] CreateRichDocument() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.PageSetup.Header.AddParagraph("Running header");
            WordParagraph footer = document.PageSetup.Footer.AddParagraph("Page ");
            footer.AddField(WordFieldType.Page);
            WordParagraph body = document.AddParagraph("Body with a note");
            body.AddFootnote("A footnote");
            document.AddParagraph("Field: ").AddField(WordFieldType.Author);
            document.AddSection();
            document.AddParagraph("Second section");
            WordTable table = document.AddTable(2, 2);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Region";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "Total";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "North";
            table.Rows[1].Cells[1].Paragraphs[0].Text = "1,200";
            document.Save();
        }
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            W.Body body = package.MainDocumentPart!.Document!.Body!;
            W.Paragraph paragraph = body.Elements<W.Paragraph>().First();
            paragraph.Append(new W.DeletedRun(new W.Run(new W.DeletedText("deleted text"))) { Id = "1", Author = "A" });
            paragraph.Append(new W.SdtRun(new W.SdtContentRun(new W.Run(new W.Text(" in a control")))));
            // A content control holding a field: its runs follow the field state, so only the result shows.
            paragraph.Append(new W.SdtRun(new W.SdtContentRun(
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin }),
                new W.Run(new W.FieldCode(" DATE ")),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }),
                new W.Run(new W.Text(" field result")),
                new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.End }))));
        }
        return stream.ToArray();
    }

    private static byte[] CreateTableDocument(string tableContent) {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.AddParagraph("Before");
            document.Save();
        }
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            W.Body body = package.MainDocumentPart!.Document!.Body!;
            var table = new W.Table("<w:tbl xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" + tableContent + "</w:tbl>");
            body.InsertAfter(table, body.Elements<W.Paragraph>().First());
            body.InsertAfter(new W.Paragraph(new W.Run(new W.Text("After"))), table);
        }
        return stream.ToArray();
    }

    // Paragraphs, list items, a hyperlink, a line break and tab, and a table with a repeated header row.
    private static byte[] CreateDocument(bool withTextBox) {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.AddParagraph("Quarterly review");
            WordParagraph mixed = document.AddParagraph("Owner:");
            mixed.AddText("\tPat").AddBreak();
            mixed.AddText("second line");
            document.AddParagraph("See ").AddHyperlink("the dashboard", new Uri("https://example.com/"));
            WordList list = document.AddList(WordListStyle.Bulleted);
            list.AddItem("First item");
            list.AddItem("Second item");
            WordTable table = document.AddTable(3, 2);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Region";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "Total";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "North";
            table.Rows[1].Cells[1].Paragraphs[0].Text = "1,200";
            table.Rows[2].Cells[0].Paragraphs[0].Text = "South";
            table.RepeatHeaderRow = true;
            document.AddParagraph("Closing note");
            if (withTextBox) {
                document.AddTextBox("Boxed note");
            }
            document.Save();
        }
        return stream.ToArray();
    }

    [Theory]
    [InlineData(ReaderProjection.Full)]
    [InlineData(ReaderProjection.TextAndMetadata)]
    [InlineData(ReaderProjection.Text)]
    public void ChunksKeepFieldResultsAndTrackedInsertions(ReaderProjection projection) {
        using WordDocument document = WordDocument.Create();
        document.Properties.Title = "Quarterly";
        document.AddParagraph("Title: ").AddField(WordFieldType.Title);
        WordParagraph inserted = document.AddParagraph("Agreed ");
        document.TrackChanges = true;
        inserted.AddText("later");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddWordHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(document.ToBytes(), "report.docx", new ReaderOptions { Projection = projection });

        string text = string.Join("\n", result.Chunks.Select(chunk => chunk.Text));
        Assert.Contains("Title: Quarterly", text);
        Assert.Contains("Agreed later", text);
    }
}
