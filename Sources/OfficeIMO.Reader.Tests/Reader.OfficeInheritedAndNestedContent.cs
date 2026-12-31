using System.IO.Compression;
using System.Text;
using System.Text.Json;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader.Excel;
using OfficeIMO.Reader.PowerPoint;
using OfficeIMO.Tests;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>Content of Office files that is defined outside the text itself, nested in drawings or next to a damaged part.</summary>
public sealed class ReaderOfficeInheritedAndNestedContentTests {
    private const string PresentationNamespaces = "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"";

    private static readonly ReaderProjection[] AllProjections = { ReaderProjection.Full, ReaderProjection.TextAndMetadata, ReaderProjection.Text };

    [Fact]
    public void ListMarkersComeFromTheShapeTheLayoutAndTheMaster() {
        string slide = Shape(2, "<p:ph type=\"title\"/>", Paragraph("Title"))
            + Shape(3, "<p:ph type=\"subTitle\" idx=\"4\"/>", Paragraph("Subtitle"))
            + Shape(4, "<p:ph idx=\"1\"/>", Paragraph("Master bullet") + Paragraph("Layout number", "<a:pPr lvl=\"1\"/>") + Paragraph("")
                + Paragraph("", "<a:pPr lvl=\"1\"><a:buAutoNum type=\"arabicPeriod\" startAt=\"3\"/></a:pPr>") + Paragraph("Next number", "<a:pPr lvl=\"1\"/>") + Paragraph("Switched off", "<a:pPr><a:buNone/></a:pPr>") + Paragraph("Own", "<a:pPr><a:buChar char=\"-\"/></a:pPr>"))
            + Shape(5, "<p:ph idx=\"1\"/>", Paragraph("Shape bullet"), "<a:lvl1pPr><a:buChar char=\"&#8594;\"/></a:lvl1pPr>")
            + Shape(6, "<p:ph idx=\"2\"/>", Paragraph("Off in layout"))
            + Shape(7, string.Empty, Paragraph("Plain box"));
        string layout = Shape(2, "<p:ph type=\"title\"/>", Paragraph("Layout title"))
            + Shape(3, "<p:ph idx=\"1\"/>", Paragraph("Prompt"), "<a:lvl2pPr><a:buFont typeface=\"+mj-lt\"/><a:buAutoNum type=\"arabicPeriod\" startAt=\"3\"/></a:lvl2pPr>")
            + Shape(4, "<p:ph idx=\"2\"/>", Paragraph("Prompt"), "<a:lvl1pPr><a:buNone/></a:lvl1pPr>")
            + Shape(5, "<p:ph type=\"subTitle\" idx=\"4\"/>", Paragraph("Prompt"));
        const string styles = "<p:txStyles><p:titleStyle><a:lvl1pPr><a:buChar char=\"T\"/></a:lvl1pPr></p:titleStyle>"
            + "<p:bodyStyle><a:lvl1pPr><a:buChar char=\"&#8226;\"/></a:lvl1pPr><a:lvl2pPr><a:buChar char=\"&#8211;\"/></a:lvl2pPr></p:bodyStyle><p:otherStyle/></p:txStyles>";
        byte[] deck = CreateDeck(slide, layout, Shape(2, "<p:ph type=\"title\"/>", Paragraph("Master")) + Shape(3, "<p:ph type=\"body\" idx=\"1\"/>", Paragraph("Master")), styles);

        foreach (ReaderProjection projection in new[] { ReaderProjection.Full, ReaderProjection.TextAndMetadata }) {
            OfficeDocumentReadResult result = Read(deck, "deck.pptx", projection);
            Assert.Equal(new[] {
                "Title||", "Subtitle||", "Master bullet|list-item|\u2022", "Layout number|list-item|3.", "Next number|list-item|4.", "Switched off||", "Own|list-item|-",
                "Shape bullet|list-item|\u2192", "Off in layout||", "Plain box||"
            }, result.Blocks.Where(block => !string.IsNullOrWhiteSpace(block.Text))
                .Select(block => block.Text + "|" + (block.Kind == "list-item" ? block.Kind : string.Empty) + "|" + block.Marker));
            Assert.Equal(result.Blocks.Single(block => block.Text == "Layout number").ListId, result.Blocks.Single(block => block.Text == "Next number").ListId);
        }
        Assert.Equal(Read(deck, "deck.pptx", ReaderProjection.TextAndMetadata).GetText(), Read(deck, "deck.pptx", ReaderProjection.Text).GetText());
    }

    [Fact]
    public void ShapesWithTheSameIdKeepTheirText() {
        byte[] deck = CreateDeck(Shape(7, string.Empty, Paragraph("First")) + Shape(7, string.Empty, Paragraph("Second")) + Shape(8, string.Empty, Paragraph("Third")));

        foreach (ReaderProjection projection in AllProjections) {
            string text = Read(deck, "deck.pptx", projection).GetText();
            Assert.All(new[] { "First", "Second", "Third" }, expected => Assert.Contains(expected, text));
        }
        IReadOnlyList<OfficeDocumentBlock> blocks = Read(deck, "deck.pptx", ReaderProjection.Full).Blocks;
        Assert.StartsWith("powerpoint-slide-0001-shape-7", blocks[0].Id);
        Assert.Equal(3, blocks.Select(block => block.Id).Distinct().Count());
    }

    [Fact]
    public void TableOnANotesPageIsRead() {
        using var saved = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create()) {
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("Slide");
            slide.Notes.Text = "Spoken";
            presentation.Save(saved);
        }
        const string table = "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"90\" name=\"Table\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>"
            + "<p:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1\" cy=\"1\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w=\"1\"/><a:gridCol w=\"1\"/></a:tblGrid>"
            + "<a:tr h=\"1\"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Region</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>North</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>";
        byte[] deck = EditParts(saved.ToArray(), "ppt/notesSlides/notesSlide1.xml", xml => xml.Replace("</p:spTree>", table + "</p:spTree>"));

        foreach (ReaderProjection projection in AllProjections) {
            string text = Read(deck, "deck.pptx", projection).GetText();
            Assert.Contains("Spoken", text);
            Assert.Contains("Region\tNorth", text);
        }
    }

    [Theory]
    [InlineData("report.xlsx", "/charts/chart", null, "Chart '")]
    [InlineData("report.xlsx", "core", null, "The core properties")]
    [InlineData("report.xlsx", "docProps/app.xml", null, "The application properties")]
    [InlineData("report.xlsx", "docProps/custom.xml", "<Properties", "The custom properties")]
    [InlineData("report.xlsx", "docProps/custom.xml", null, "The custom properties")]
    [InlineData("report.docx", "/charts/chart", null, "A chart was not read")]
    [InlineData("report.docx", "core", "<cp:coreProperties", "The core properties")]
    [InlineData("report.docx", "core", "<cp:wrong xmlns:cp=\"urn:wrong\"/>", "The core properties")]
    [InlineData("report.docx", "core", null, "The core properties")]
    [InlineData("report.pptx", "core", "<cp:coreProperties", "The core properties")]
    [InlineData("report.pptx", "core", null, "The core properties")]
    public void DamagedOptionalPartLeavesTheRestReadableAndIsReported(string name, string part, string? content, string warning) {
        using var saved = new MemoryStream();
        var data = new OfficeChartData(new[] { "North" }, new[] { new OfficeSeries("Orders", new double[] { 1 }) });
        if (name.EndsWith(".xlsx", StringComparison.Ordinal)) {
            using ExcelDocument workbook = ExcelDocument.Create();
            workbook.AddSheet("Report").Cell(1, 1).Value("Kept text");
            workbook.CustomProperties.Set("Region", new OfficeCustomProperty("North"));
            workbook["Report"].AddChart(OfficeChartType.Line, data);
            workbook.Save(saved);
        } else if (name.EndsWith(".pptx", StringComparison.Ordinal)) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Kept text");
            presentation.Properties.Title = "Title";
            presentation.Save(saved);
        } else {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Kept text");
            document.AddChart(OfficeChartType.Line, data, new WordChartOptions());
            document.Properties.Title = "Title";
            document.Save(saved);
        }
        byte[] file = EditParts(saved.ToArray(), part, _ => content);

        foreach (ReaderProjection projection in AllProjections) {
            OfficeDocumentReadResult result = Read(file, name, projection);
            Assert.Contains("Kept text", result.GetText());
            if (projection != ReaderProjection.Text) Assert.Contains(result.Diagnostics, item => item.Message.Contains(warning) && item.Severity == OfficeDiagnosticSeverity.Warning);
        }
    }

    [Theory]
    [InlineData("core", "The core properties")]
    [InlineData("docProps/custom.xml", "The custom properties")]
    public void MissingPropertiesOfAWorkbookMarkedAsSignedAreReported(string part, string warning) {
        // The mark for a signature makes the workbook load as a whole instead of sheet by sheet.
        byte[] file = EditParts(CreateEmptyWorkbook(), "docProps/app.xml", static xml => xml.Replace("</Properties>", "<DigSig/></Properties>"));

        OfficeDocumentReadResult result = Read(EditParts(file, part, static _ => null), "report.xlsx", ReaderProjection.Full);

        Assert.Contains(result.Diagnostics, item => item.Message.Contains(warning));
        Assert.DoesNotContain(Read(file, "report.xlsx", ReaderProjection.Full).Diagnostics, static item => item.Message.Contains("properties of the workbook"));
    }

    [Fact]
    public void IncrementalReadOfAnEmptyWorkbookReportsDamagedProperties() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            File.WriteAllBytes(path, EditParts(CreateEmptyWorkbook(), "core", static _ => null));
            ReaderChunk chunk = Assert.Single(new OfficeDocumentReaderBuilder().AddExcelHandler().Build().Enumerate(path));

            Assert.Empty(chunk.Text);
            Assert.Contains(chunk.Warnings!, static warning => warning.Contains("The core properties"));
        } finally {
            File.Delete(path);
        }
    }

    private static byte[] CreateEmptyWorkbook() {
        using ExcelDocument workbook = ExcelDocument.Create();
        workbook.AddSheet("Report");
        workbook.Properties.Title = "Title";
        workbook.ApplicationProperties.Company = "Example";
        workbook.CustomProperties.Set("Region", new OfficeCustomProperty("North"));
        return workbook.ToBytes();
    }

    [Fact]
    public void GroupWithoutUsableShapesInABinaryPresentationLeavesTheRestReadable() {
        byte[] file;
        using (PowerPointDocument presentation = PowerPointDocument.Create()) {
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("Kept text");
            OfficeLength size = OfficeLength.Points(50);
            slide.GroupShapes(new PowerPointShape[] { slide.AddRectangle(size, size, size, size), slide.AddRectangle(size, size, size, size) }, "Group");
            file = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        }
        // Gives the shapes of the group, which follow the record of the group itself, a shape type that does not exist.
        int group = Enumerable.Range(0, file.Length - 8).Last(index => BitConverter.ToUInt32(file, index) == 0xF003000F);
        int end = group + 8 + BitConverter.ToInt32(file, group + 4), shapes = 0;
        for (int record = group + 8; record < end; record += 8 + BitConverter.ToInt32(file, record + 4)) {
            if (shapes++ == 0) continue;
            int shape = Enumerable.Range(record, 64).First(index => BitConverter.ToUInt16(file, index) == 0xF00A) - 2;
            BitConverter.GetBytes((ushort)(1000 << 4 | 2)).CopyTo(file, shape);
        }
        Assert.Equal(3, shapes);

        Assert.Contains("Kept text", Read(file, "deck.ppt", ReaderProjection.Full).GetText());
    }

    [Fact]
    public void ChartSheetIsReadAtItsPlace() {
        byte[] file;
        using (ExcelDocument workbook = ExcelDocument.Create()) {
            ExcelSheet sheet = workbook.AddSheet("Data");
            sheet.Cell(1, 1).Value("Region");
            sheet.Cell(1, 2).Value("Orders");
            sheet.Cell(2, 1).Value("North");
            sheet.Cell(2, 2).Value(5);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B2", new ExcelChartOptions { ChartSheetName = "Trend", Title = "Orders by region" });
            chart.SetValueAxisTitle("Count");
            file = workbook.ToBytes();
        }

        OfficeDocumentReadResult result = Read(file, "book.xlsx", ReaderProjection.Full);

        ReaderChunk chunk = Assert.Single(result.Chunks, item => item.Location.Sheet == "Trend");
        Assert.Equal("Chart: Orders by region\nAxis titles: Count\nSeries: Orders\nCategories: North", chunk.Text);
        Assert.Contains("Orders by region", result.GetText());
        Assert.DoesNotContain(result.Diagnostics, item => item.Message.Contains("Trend"));

        // A cell range has nothing to select on a chart sheet, but a wrong name is still an error.
        OfficeDocumentReadResult ReadRange(string? name) => new OfficeDocumentReaderBuilder()
            .AddExcelHandler(new ReaderExcelOptions { SheetName = name, A1Range = "A1:B2" }).Build().ReadDocument(file, "book.xlsx");
        Assert.DoesNotContain("Orders by region", ReadRange("Trend").GetText());
        Assert.Equal("Data", Assert.Single(ReadRange(null).Chunks).Location.Sheet);
        Assert.Throws<KeyNotFoundException>(() => ReadRange("Missing"));
    }

    [Fact]
    public void ChartSheetIsReadWhenTheWorksheetsAreTooLarge() {
        byte[] file;
        using (ExcelDocument workbook = ExcelDocument.Create()) {
            ExcelSheet sheet = workbook.AddSheet("Data");
            for (int row = 1; row <= 3; row++) {
                sheet.Cell(row, 1).Value("Item " + row);
                sheet.Cell(row, 2).Value(row);
            }
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new ExcelChartOptions { ChartSheetName = "Trend", Title = "Orders by region" });
            file = workbook.ToBytes();
        }

        OfficeDocumentReadResult result = new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { MaxProjectedCells = 1 }).Build()
            .ReadDocument(file, "book.xlsx");

        Assert.Contains("Orders by region", result.GetText());
        Assert.Contains(result.Diagnostics, item => item.Message.Contains("The cells of worksheet 'Data' were not read"));
        // Without the chart nothing of the workbook was read.
        byte[] damaged = EditParts(file, "/charts/chart", _ => "<c:chartSpace");
        Assert.Throws<OfficeLimitExceededException>(() => new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { MaxProjectedCells = 1 }).Build()
            .ReadDocument(damaged, "book.xlsx"));
    }

    [Fact]
    public void DamagedPropertiesAreReportedForAPresentationWithoutShownSlides() {
        byte[] file;
        using (PowerPointDocument presentation = PowerPointDocument.Create()) {
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("Hidden text");
            slide.Hidden = true;
            presentation.Properties.Title = "Title";
            file = presentation.ToBytes();
        }

        OfficeDocumentReadResult result = new OfficeDocumentReaderBuilder().AddPowerPointHandler(new ReaderPowerPointOptions { IncludeHiddenSlides = false }).Build()
            .ReadDocument(EditParts(file, "core", _ => "<cp:coreProperties"), "deck.pptx");

        Assert.Empty(result.Chunks);
        Assert.Single(result.Diagnostics, item => item.Message.Contains("The core properties"));
    }

    [Fact]
    public void ChartSheetsOfABinaryWorkbookAreReadOrReported() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "excel-populated-macro.xls");

        OfficeDocumentReadResult result = Read(File.ReadAllBytes(path), "book.xls", ReaderProjection.Full);

        ReaderChunk chart = Assert.Single(result.Chunks, item => item.Location.Sheet == "b_chart");
        Assert.EndsWith("Series: Preserved series\nCategories: Alpha; Beta; Gamma", chart.Text);
        Assert.Contains(result.Diagnostics, item => item.Message == "Chart sheet 'c_chart' was not read.");
        Assert.DoesNotContain(result.Diagnostics, item => item.Message.Contains("'b_chart'"));
    }

    [Fact]
    public void WordChartHasItsValuesInAVisual() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body");
        document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "North", "South" }, new[] { new OfficeSeries("Orders", new[] { 10.5, 20 }) }),
            new WordChartOptions { Title = "Sales" });
        using var saved = new MemoryStream();
        document.Save(saved);

        OfficeDocumentReadResult result = Read(saved.ToArray(), "report.docx", ReaderProjection.Full);

        ReaderVisual visual = Assert.Single(result.Visuals);
        Assert.Equal("chart", visual.Kind);
        using JsonDocument payload = JsonDocument.Parse(visual.Content);
        Assert.Equal("Sales", payload.RootElement.GetProperty("title").GetString());
        Assert.Equal(new[] { "North", "South" }, payload.RootElement.GetProperty("categories").EnumerateArray().Select(item => item.GetString()));
        Assert.Equal(new[] { 10.5, 20 }, payload.RootElement.GetProperty("series")[0].GetProperty("values").EnumerateArray().Select(item => item.GetDouble()));
        Assert.Contains(result.Blocks, block => block.Location.BlockAnchor == visual.Location!.BlockAnchor && block.Text.StartsWith("Sales", StringComparison.Ordinal));
    }

    [Fact]
    public void ValuesOfAWordChartWithAMixedTitleAreRead() {
        byte[] file;
        using (WordDocument document = WordDocument.Create()) {
            document.AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "North" }, new[] { new OfficeSeries("Orders", new double[] { 7 }) }), new WordChartOptions { Title = "Sales" });
            file = document.ToBytes();
        }
        file = EditParts(file, "/charts/chart", xml => {
            int title = xml.IndexOf("Sales", StringComparison.Ordinal);
            int end = xml.IndexOf("</a:r>", title, StringComparison.Ordinal) + "</a:r>".Length;
            return xml.Insert(end, "<a:r><a:rPr sz=\"3000\" b=\"1\" i=\"1\"><a:latin typeface=\"Courier New\"/></a:rPr><a:t> total</a:t></a:r>");
        });

        ReaderVisual visual = Assert.Single(Read(file, "report.docx", ReaderProjection.Full).Visuals);

        using JsonDocument payload = JsonDocument.Parse(visual.Content);
        Assert.Equal("Sales total", payload.RootElement.GetProperty("title").GetString());
        Assert.Equal(7, payload.RootElement.GetProperty("series")[0].GetProperty("values")[0].GetDouble());
    }

    [Fact]
    public void EmptyCellOfAWordChartIsNotReadAsZero() {
        byte[] file;
        using (WordDocument document = WordDocument.Create()) {
            document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "North", "South" }, new[] { new OfficeSeries("Orders", new double[] { 7, 8 }) }), new WordChartOptions { Title = "Sales" });
            file = document.ToBytes();
        }
        // A three-dimensional chart with drawn shapes on it, and no value for the second category.
        file = EditParts(file, "/charts/chart", xml => {
            int value = xml.LastIndexOf("<c:pt idx=\"1\">", StringComparison.Ordinal);
            xml = xml.Remove(value, xml.IndexOf("</c:pt>", value, StringComparison.Ordinal) + "</c:pt>".Length - value);
            return xml.Replace("c:barChart>", "c:bar3DChart>").Replace("</c:chartSpace>", "<c:userShapes xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId99\"/></c:chartSpace>");
        });

        ReaderVisual visual = Assert.Single(Read(file, "report.docx", ReaderProjection.Full).Visuals);

        using JsonDocument payload = JsonDocument.Parse(visual.Content);
        JsonElement values = payload.RootElement.GetProperty("series")[0].GetProperty("values");
        Assert.Equal(7, values[0].GetDouble());
        Assert.Equal(JsonValueKind.Null, values[1].ValueKind);
    }

    [Fact]
    public void PropertiesOverTheCharacterLimitAreNotReportedAsDamaged() {
        byte[] file;
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("Body");
            document.Properties.Title = "Title";
            file = document.ToBytes();
        }
        file = EditParts(file, "core", xml => xml + "<!--" + new string('x', 300_000) + "-->");
        var options = new ReaderOptions { OpenXmlMaxCharactersInPart = 200_000 };

        Exception exception = Assert.ThrowsAny<Exception>(() => ReaderTestReaders.All.ReadDocument(file, "report.docx", options));

        Assert.Contains("MaxCharacters", exception.ToString());
    }

    [Fact]
    public void DamagedChartAloneInAFootnoteIsReported() {
        byte[] file;
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("Body").AddFootnote("Note text");
            file = document.ToBytes();
        }
        const string chart = "<w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"9\" cy=\"9\"/><wp:docPr id=\"8\" name=\"Chart\"/>"
            + "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
            + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId99\"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
        file = EditParts(file, "word/footnotes.xml", xml => {
            int text = xml.IndexOf("Note text", StringComparison.Ordinal);
            int start = xml.LastIndexOf("<w:r>", text, StringComparison.Ordinal);
            int end = xml.IndexOf("</w:r>", text, StringComparison.Ordinal) + "</w:r>".Length;
            return xml.Substring(0, start) + chart + xml.Substring(end);
        });

        OfficeDocumentReadResult result = Read(file, "report.docx", ReaderProjection.Full);

        Assert.Contains("Body", result.GetText());
        Assert.Single(result.Diagnostics, item => item.Message.StartsWith("A chart was not read", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("group")]
    [InlineData("canvas")]
    [InlineData("lockedCanvas")]
    [InlineData("textBox")]
    public void ChartAndTextInsideADrawingAreReadOnce(string container) {
        using var saved = new MemoryStream();
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("Body");
            document.AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "North" }, new[] { new OfficeSeries("Orders", new double[] { 10 }) }), new WordChartOptions { Title = "Nested chart" });
            document.Save(saved);
        }
        byte[] file = EditParts(saved.ToArray(), "word/document.xml", xml => Nest(xml, container));

        foreach (ReaderProjection projection in AllProjections) {
            string text = string.Join("\n", Read(file, "report.docx", projection).Chunks.Select(chunk => chunk.Text));
            Assert.Equal(1, Count(text, "Nested chart"));
            Assert.Equal(1, Count(text, "Nested text"));
        }
        Assert.Single(Read(file, "report.docx", ReaderProjection.Full).Visuals);
    }

    // Puts the document's chart into another drawing, next to text, with the fallback that Word writes for older versions.
    private static string Nest(string xml, string container) {
        int start = xml.IndexOf("<w:drawing", StringComparison.Ordinal), end = xml.IndexOf("</w:drawing>", StringComparison.Ordinal) + "</w:drawing>".Length;
        string chart = xml.Substring(start, end - start);
        int graphic = chart.IndexOf("<a:graphic", StringComparison.Ordinal);
        string graphicXml = chart.Substring(graphic, chart.IndexOf("</a:graphic>", StringComparison.Ordinal) + "</a:graphic>".Length - graphic);
        const string a = "http://schemas.openxmlformats.org/drawingml/2006/main", word = "http://schemas.microsoft.com/office/word/2010/";
        const string text = "<w:p><w:r><w:t>Nested text</w:t></w:r></w:p>";
        string box(string content) => "<wps:wsp xmlns:wps=\"" + word + "wordprocessingShape\"><wps:cNvSpPr txBox=\"1\"/><wps:spPr/><wps:txbx><w:txbxContent>" + content + "</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>";
        string frame = "<wpg:graphicFrame xmlns:wpg=\"" + word + "wordprocessingGroup\"><wpg:cNvPr id=\"9\" name=\"Chart\"/><wpg:cNvFrPr/><wpg:xfrm/>" + graphicXml + "</wpg:graphicFrame>";
        (string kind, string content, string requires) = container switch {
            "group" => (word + "wordprocessingGroup", "<wpg:wgp xmlns:wpg=\"" + word + "wordprocessingGroup\"><wpg:cNvGrpSpPr/><wpg:grpSpPr/>" + box(text) + frame + "</wpg:wgp>", "wordprocessingGroup"),
            "canvas" => (word + "wordprocessingCanvas", "<wpc:wpc xmlns:wpc=\"" + word + "wordprocessingCanvas\"><wpc:bg/><wpc:whole/>" + box(text) + frame + "</wpc:wpc>", "wordprocessingCanvas"),
            "textBox" => (word + "wordprocessingShape", box(text + "<w:p><w:r>" + chart + "</w:r></w:p>"), "wordprocessingShape"),
            _ => ("http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas", "<lc:lockedCanvas xmlns:lc=\"http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas\"><a:nvGrpSpPr/><a:grpSpPr/>"
                + "<a:sp><a:spPr/><a:txSp><a:txBody><a:bodyPr/><a:p><a:r><a:t>Nested text</a:t></a:r></a:p></a:txBody></a:txSp></a:sp>"
                + "<a:graphicFrame><a:nvGraphicFramePr/>" + graphicXml + "<a:xfrm/></a:graphicFrame></lc:lockedCanvas>", string.Empty)
        };
        // Word shows neither what an extension list holds nor what stands between the begin and separate marks of a field.
        string extension = "<a:extLst xmlns:a=\"" + a + "\"><a:ext uri=\"{0}\">" + (container == "lockedCanvas" ? "<a:p><a:r><a:t>Nested text</a:t></a:r></a:p>" : string.Empty) + frame + "</a:ext></a:extLst>";
        string hidden = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r>" + chart + "</w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        content = container == "textBox" ? content.Replace("</w:txbxContent>", hidden + "</w:txbxContent>")
            : content.Insert(content.LastIndexOf("</", StringComparison.Ordinal), extension);
        string drawing = "<w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"900000\" cy=\"900000\"/><wp:docPr id=\"8\" name=\"Outer\"/>"
            + "<a:graphic xmlns:a=\"" + a + "\"><a:graphicData uri=\"" + kind + "\">" + content + "</a:graphicData></a:graphic></wp:inline></w:drawing>";
        if (requires.Length > 0) {
            drawing = "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:q=\"" + word + requires + "\" Requires=\"q\">" + drawing
                + "</mc:Choice><mc:Fallback><w:pict><v:shape xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:textbox><w:txbxContent>" + text + "</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>";
        }
        return xml.Substring(0, start) + drawing + xml.Substring(end);
    }

    private static int Count(string text, string value) => text.Split(new[] { value }, StringSplitOptions.None).Length - 1;

    private static OfficeDocumentReadResult Read(byte[] file, string name, ReaderProjection projection) =>
        ReaderTestReaders.All.ReadDocument(file, name, new ReaderOptions { Projection = projection });

    private static string Paragraph(string text, string properties = "") => "<a:p>" + properties + (text.Length == 0 ? string.Empty : "<a:r><a:t>" + text + "</a:t></a:r>") + "</a:p>";

    private static string Shape(int id, string placeholder, string paragraphs, string listStyle = "") =>
        "<p:sp><p:nvSpPr><p:cNvPr id=\"" + id + "\" name=\"Shape " + id + "\"/><p:cNvSpPr/><p:nvPr>" + placeholder + "</p:nvPr></p:nvSpPr><p:spPr/>"
        + "<p:txBody><a:bodyPr/><a:lstStyle>" + listStyle + "</a:lstStyle>" + paragraphs + "</p:txBody></p:sp>";

    private static byte[] CreateDeck(string slideShapes, string layoutShapes = "", string masterShapes = "", string masterStyles = "") {
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        const string contentType = "application/vnd.openxmlformats-officedocument.presentationml.";
        string tree(string shapes) => "<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>" + shapes + "</p:spTree></p:cSld>";
        string related(params (string Type, string Target)[] parts) => "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + string.Concat(parts.Select((part, index) => "<Relationship Id=\"rId" + (index + 1) + "\" Type=\"" + relationships + part.Type + "\" Target=\"" + part.Target + "\"/>")) + "</Relationships>";
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            void Add(string name, string xml) {
                using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(xml);
            }
            Add("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Override PartName=\"/ppt/presentation.xml\" ContentType=\"" + contentType + "presentation.main+xml\"/><Override PartName=\"/ppt/slides/slide1.xml\" ContentType=\"" + contentType + "slide+xml\"/>"
                + "<Override PartName=\"/ppt/slideLayouts/slideLayout1.xml\" ContentType=\"" + contentType + "slideLayout+xml\"/><Override PartName=\"/ppt/slideMasters/slideMaster1.xml\" ContentType=\"" + contentType + "slideMaster+xml\"/></Types>");
            Add("_rels/.rels", related(("officeDocument", "ppt/presentation.xml")));
            Add("ppt/presentation.xml", "<p:presentation " + PresentationNamespaces + "><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rId1\"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id=\"256\" r:id=\"rId2\"/></p:sldIdLst>"
                + "<p:sldSz cx=\"9144000\" cy=\"6858000\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>");
            Add("ppt/_rels/presentation.xml.rels", related(("slideMaster", "slideMasters/slideMaster1.xml"), ("slide", "slides/slide1.xml")));
            Add("ppt/slides/slide1.xml", "<p:sld " + PresentationNamespaces + ">" + tree(slideShapes) + "</p:sld>");
            Add("ppt/slides/_rels/slide1.xml.rels", related(("slideLayout", "../slideLayouts/slideLayout1.xml")));
            Add("ppt/slideLayouts/slideLayout1.xml", "<p:sldLayout " + PresentationNamespaces + ">" + tree(layoutShapes) + "</p:sldLayout>");
            Add("ppt/slideLayouts/_rels/slideLayout1.xml.rels", related(("slideMaster", "../slideMasters/slideMaster1.xml")));
            Add("ppt/slideMasters/slideMaster1.xml", "<p:sldMaster " + PresentationNamespaces + ">" + tree(masterShapes)
                + "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>"
                + "<p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst>" + masterStyles + "</p:sldMaster>");
            Add("ppt/slideMasters/_rels/slideMaster1.xml.rels", related(("slideLayout", "../slideLayouts/slideLayout1.xml")));
        }
        return stream.ToArray();
    }

    // Rewrites the parts whose name contains the text, or removes them when the edit returns null.
    private static byte[] EditParts(byte[] package, string name, Func<string, string?> edit) {
        using var stream = new MemoryStream();
        stream.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry[] entries = archive.Entries.Where(entry => entry.FullName.Contains(name) && !entry.FullName.EndsWith(".rels", StringComparison.Ordinal)).ToArray();
            Assert.NotEmpty(entries);
            foreach (ZipArchiveEntry entry in entries) {
                string xml;
                using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
                string fullName = entry.FullName;
                entry.Delete();
                if (edit(xml) is not { } changed) continue;
                using var writer = new StreamWriter(archive.CreateEntry(fullName).Open(), new UTF8Encoding(false));
                writer.Write(changed);
            }
        }
        return stream.ToArray();
    }
}
