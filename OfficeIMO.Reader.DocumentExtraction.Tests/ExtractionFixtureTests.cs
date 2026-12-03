using System.IO.Compression;
using Microsoft.Extensions.AI;
using Microsoft.Extensions.Documents;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.Email;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using Xunit;
using static OfficeIMO.Reader.DocumentExtraction.Tests.ExtractionMappingTests;

namespace OfficeIMO.Reader.DocumentExtraction.Tests;

/// <summary>Real documents produced by the OfficeIMO engines (or written by hand for HTML and EPUB) through the client.</summary>
public sealed class ExtractionFixtureTests {
    private static readonly OfficeIMODocumentExtractionClient Client = new(builder => builder.AddAllOfficeIMOHandlers());

    [Fact]
    public async Task WordDocumentKeepsHeadingsListsTablesAndImages() {
        byte[] bytes;
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("Policy").Style = WordParagraphStyles.Heading1;
            document.AddParagraph("Applies to all staff.");
            WordList list = document.AddList(WordListStyle.Bulleted);
            list.AddItem("First rule");
            list.AddItem("Second rule");
            WordTable totals = document.AddTable(2, 2);
            totals.Rows[0].Cells[0].Paragraphs[0].Text = "Region";
            totals.Rows[0].Cells[1].Paragraphs[0].Text = "Total";
            totals.Rows[1].Cells[0].Paragraphs[0].Text = "North";
            totals.Rows[1].Cells[1].Paragraphs[0].Text = "10";
            WordImage image = document.AddParagraph("Logo:").AddImage(ImagePath);
            image.AltText = "Company logo";
            bytes = document.ToBytes();
        }

        ExtractionDocument extracted = await ExtractAsync(bytes, "policy.docx");

        ExtractionDocumentSection policy = extracted.Sections[0];
        var heading = Assert.IsType<ExtractionDocumentTextElement>(policy.Elements[0]);
        Assert.Equal(("heading", 1), (heading.Role, heading.HeadingLevel));
        ExtractionDocumentElement[] content = extracted.EnumerateContent().ToArray();
        Assert.Contains(content, element => element is ExtractionDocumentTextElement { Role: null } && Text(element) == "Applies to all staff.");
        Assert.Equal(2, content.OfType<ExtractionDocumentTextElement>().Count(element => element.Role == "listItem"));
        // The table has no header row in Word, so no cell is a column header, and its text projection is not repeated.
        ExtractionDocumentTableElement table = Assert.Single(content.OfType<ExtractionDocumentTableElement>());
        Assert.Equal((2, 2), (table.Cells.RowCount, table.Cells.ColumnCount));
        Assert.Equal("Region", Text(table.Cells[0, 0]!.Content!));
        Assert.All(table.Cells, cell => Assert.Null(cell.Role));
        Assert.DoesNotContain(content, element => element is ExtractionDocumentTextElement && Text(element).Contains("Region"));
        // Word reports no position for images, so the image sits in its own trailing section.
        ExtractionDocumentImageElement logo = Assert.IsType<ExtractionDocumentImageElement>(Assert.Single(extracted.Sections[^1].Elements));
        Assert.Equal("Company logo", logo.AlternativeText);
        Assert.IsType<OfficeDocumentReadResult>(extracted.RawRepresentation);
    }

    [Fact]
    public async Task SpreadsheetBecomesATableOnItsSheetFrame() {
        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Budget");
            sheet.Cell(1, 1).SetValue("Item");
            sheet.Cell(1, 2).SetValue("Cost");
            sheet.Cell(2, 1).SetValue("Paper");
            sheet.Cell(2, 2).SetValue(12);
            bytes = document.ToBytes();
        }

        ExtractionDocument extracted = await ExtractAsync(bytes, "budget.xlsx");

        ExtractionDocumentTableElement table = Assert.Single(extracted.EnumerateContent().OfType<ExtractionDocumentTableElement>());
        Assert.Contains(table.Cells, cell => cell.Content is ExtractionDocumentTextElement text && Text(text) == "Paper");
        ExtractionDocumentSourcePage frame = Assert.Single(table.Sources).Page;
        Assert.Equal("sheet-Budget", frame.Identifier);
        Assert.Equal("Budget", table.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.Sheet]);
    }

    [Fact]
    public async Task PresentationSlidesBecomeNumberedFrames() {
        byte[] bytes;
        using (PowerPointDocument presentation = PowerPointDocument.Create()) {
            presentation.AddSlide().AddTextBox("Intro slide");
            presentation.AddSlide().AddTextBox("Details slide");
            bytes = presentation.ToBytes();
        }

        ExtractionDocument extracted = await ExtractAsync(bytes, "deck.pptx");

        ExtractionDocumentElement details = extracted.EnumerateContent().Single(element => element is ExtractionDocumentTextElement && Text(element).Contains("Details slide"));
        ExtractionDocumentSourcePage frame = Assert.Single(details.Sources).Page;
        Assert.Equal(2, frame.PageNumber);
        Assert.Contains(extracted.SourcePages, page => page.PageNumber == 1);
    }

    [Fact]
    public async Task PdfHeadingsOpenSectionsOnSizedPages() {
        PdfDocument pdf = PdfDocument.Create(
            builder => builder.Content(content => content.H1("PDF Title").AddParagraph("This is a PDF body.")),
            new PdfCreateOptions { PageSetup = { Size = new PdfPageSize(OfficeLength.Points(420), OfficeLength.Points(360)) } });

        ExtractionDocument extracted = await ExtractAsync(pdf.ToBytes(), "report.pdf");

        ExtractionDocumentSection section = extracted.Sections.Single(candidate => candidate.Elements.FirstOrDefault() is ExtractionDocumentTextElement { Role: "heading" });
        Assert.Equal("PDF Title", Text(section.Elements[0]));
        Assert.Contains(extracted.EnumerateContent(), element => element is ExtractionDocumentTextElement && Text(element).Contains("This is a PDF body."));
        ExtractionDocumentSourcePage page = Assert.Single(extracted.SourcePages);
        Assert.Equal(1, page.PageNumber);
        Assert.Equal(new ExtractionDocumentPageDimensions(420, 360), page.Dimensions);
        Assert.Equal(ExtractionDocumentCoordinateOrigin.BottomLeft, page.CoordinateOrigin);
        Assert.Same(page, Assert.Single(section.Elements[0].Sources).Page);
    }

    [Fact]
    public async Task ArchivedPdfMembersKeepDistinctPageFramesAndAppearOnce() {
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true)) {
            AddMember("north.pdf", "North contract", 420);
            AddMember("south.pdf", "South contract", 560);

            void AddMember(string name, string text, int width) {
                PdfDocument pdf = PdfDocument.Create(
                    builder => builder.Content(content => content.AddParagraph(text)),
                    new PdfCreateOptions { PageSetup = { Size = new PdfPageSize(OfficeLength.Points(width), OfficeLength.Points(360)) } });
                using Stream destination = archive.CreateEntry(name).Open();
                byte[] bytes = pdf.ToBytes();
                destination.Write(bytes, 0, bytes.Length);
            }
        }

        ExtractionDocument extracted = await ExtractAsync(buffer.ToArray(), "contracts.zip");
        var textElements = extracted.EnumerateContent().OfType<ExtractionDocumentTextElement>().ToArray();
        var north = Assert.Single(textElements, element => Text(element).Contains("North contract", StringComparison.Ordinal));
        var south = Assert.Single(textElements, element => Text(element).Contains("South contract", StringComparison.Ordinal));
        ExtractionDocumentSourcePage northFrame = Assert.Single(north.Sources).Page;
        ExtractionDocumentSourcePage southFrame = Assert.Single(south.Sources).Page;

        Assert.Equal(2, extracted.SourcePages.Count);
        Assert.NotEqual(northFrame.Identifier, southFrame.Identifier);
        Assert.Equal(1, northFrame.PageNumber);
        Assert.Equal(1, southFrame.PageNumber);
        Assert.Equal(new ExtractionDocumentPageDimensions(420, 360), northFrame.Dimensions);
        Assert.Equal(new ExtractionDocumentPageDimensions(560, 360), southFrame.Dimensions);
        Assert.Contains("north.pdf", Assert.IsType<string>(north.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]));
        Assert.Contains("south.pdf", Assert.IsType<string>(south.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]));
    }

    [Fact]
    public async Task ArchivedWorkbooksKeepTheirOwnTablesAndSheetFrames() {
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true)) {
            AddMember("north/budget.xlsx", "North ledger", 900);
            AddMember("south/budget.xlsx", "South ledger", 750);

            void AddMember(string name, string label, int amount) {
                using var workbook = ExcelDocument.Create();
                ExcelSheet sheet = workbook.AddSheet("Summary");
                sheet.Cell(1, 1).SetValue("Area");
                sheet.Cell(1, 2).SetValue("Revenue");
                sheet.Cell(2, 1).SetValue(label);
                sheet.Cell(2, 2).SetValue(amount);
                using Stream destination = archive.CreateEntry(name).Open();
                byte[] bytes = workbook.ToBytes();
                destination.Write(bytes, 0, bytes.Length);
            }
        }

        ExtractionDocument extracted = await ExtractAsync(buffer.ToArray(), "budgets.zip");
        var tables = extracted.EnumerateContent().OfType<ExtractionDocumentTableElement>().ToArray();
        Assert.Equal(2, tables.Length);
        Assert.Equal(2, extracted.SourcePages.Count);

        var north = Assert.Single(tables, table => Text(table.Cells[1, 0]!.Content!) == "North ledger");
        var south = Assert.Single(tables, table => Text(table.Cells[1, 0]!.Content!) == "South ledger");
        Assert.Equal("900", Text(north.Cells[1, 1]!.Content!));
        Assert.Equal("750", Text(south.Cells[1, 1]!.Content!));
        Assert.NotEqual(Assert.Single(north.Sources).Page.Identifier, Assert.Single(south.Sources).Page.Identifier);
        Assert.Contains("north/budget.xlsx", Assert.IsType<string>(north.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]));
        Assert.Contains("south/budget.xlsx", Assert.IsType<string>(south.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]));
    }

    [Fact]
    public async Task HtmlBodyOfEmbeddedEmailIsMappedOnceWithItsNestedTable() {
        string message = string.Join("\r\n", new[] {
            "MIME-Version: 1.0", "Subject: Cover", "Content-Type: multipart/mixed; boundary=example",
            "", "--example", "Content-Type: text/plain", "", "Cover letter.", "--example",
            "Content-Type: message/rfc822", "Content-Disposition: attachment; filename=invoice.eml",
            "", "MIME-Version: 1.0", "Subject: Invoice", "Content-Type: text/html; charset=utf-8",
            "", "<html><body><p>Invoice body token</p><table><tr><th>Revenue</th></tr><tr><td>900</td></tr></table></body></html>",
            "--example--", ""
        });

        ExtractionDocument extracted = await ExtractAsync(System.Text.Encoding.UTF8.GetBytes(message), "cover.eml");
        ExtractionDocumentElement[] elements = extracted.EnumerateContent().ToArray();
        var body = Assert.Single(elements.OfType<ExtractionDocumentTextElement>(),
            element => Text(element).Contains("Invoice body token", StringComparison.Ordinal));
        var table = Assert.Single(elements.OfType<ExtractionDocumentTableElement>());

        Assert.Equal("Revenue", Text(table.Cells[0, 0]!.Content!));
        Assert.Equal("900", Text(table.Cells[1, 0]!.Content!));
        string path = Assert.IsType<string>(body.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]);
        Assert.Contains("invoice.eml", path);
        Assert.EndsWith("::email-body.html", path);
        Assert.Equal(path, table.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]);
    }

    [Fact]
    public async Task ZipAttachedToEmailMapsEachMemberTableOnceAtItsFullSourcePath() {
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true)) {
            Write(archive, "a/metrics.csv", "Region,Revenue\r\nNorth,900\r\n");
            Write(archive, "b/metrics.csv", "Region,Revenue\r\nSouth,750\r\n");
        }
        string message = string.Join("\r\n", new[] {
            "MIME-Version: 1.0", "Subject: Report", "Content-Type: multipart/mixed; boundary=example",
            "", "--example", "Content-Type: text/plain", "", "Two regional reports.", "--example",
            "Content-Type: application/zip", "Content-Disposition: attachment; filename=bundle.zip",
            "Content-Transfer-Encoding: base64", "",
            Convert.ToBase64String(buffer.ToArray(), Base64FormattingOptions.InsertLineBreaks),
            "--example--", ""
        });

        ExtractionDocument extracted = await ExtractAsync(System.Text.Encoding.UTF8.GetBytes(message), "report.eml");

        ExtractionDocumentTextElement attachment = Assert.Single(extracted.EnumerateContent()
            .OfType<ExtractionDocumentTextElement>(), item => item.Role == "email-attachment");
        Assert.Contains("Attachment: bundle.zip", Text(attachment), StringComparison.Ordinal);
        Assert.Equal("report.eml!/bundle.zip", attachment.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]);

        ExtractionDocumentTableElement[] tables = extracted.EnumerateContent().OfType<ExtractionDocumentTableElement>().ToArray();
        Assert.Equal(2, tables.Length);
        ExtractionDocumentTableElement north = Assert.Single(tables, table => Text(table.Cells[1, 0]!.Content!) == "North");
        ExtractionDocumentTableElement south = Assert.Single(tables, table => Text(table.Cells[1, 0]!.Content!) == "South");
        Assert.Equal("900", Text(north.Cells[1, 1]!.Content!));
        Assert.Equal("750", Text(south.Cells[1, 1]!.Content!));
        Assert.Equal("report.eml!/bundle.zip::a/metrics.csv",
            north.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]);
        Assert.Equal("report.eml!/bundle.zip::b/metrics.csv",
            south.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]);

        OfficeDocumentNestedResult zip = Assert.Single(
            Assert.IsType<OfficeDocumentReadResult>(extracted.RawRepresentation).NestedDocuments,
            member => member.Path == "report.eml!/bundle.zip");
        Assert.Equal(new[] { "bundle.zip::a/metrics.csv", "bundle.zip::b/metrics.csv" },
            zip.Document.NestedDocuments.Select(member => member.Path));
    }

    [Fact]
    public async Task ArchivedEmailAttachmentSummaryAppearsOnceAtItsSourcePath() {
        string message = string.Join("\r\n", new[] {
            "MIME-Version: 1.0", "Subject: Report", "Content-Type: multipart/mixed; boundary=example",
            "", "--example", "Content-Type: text/plain", "", "Quarterly report.", "--example",
            "Content-Type: application/octet-stream", "Content-Disposition: attachment; filename=invoice.bin",
            "Content-Transfer-Encoding: base64", "", "AQIDBA==", "--example--", ""
        });
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true)) {
            Write(archive, "report.eml", message);
        }

        ExtractionDocument extracted = await ExtractAsync(buffer.ToArray(), "outer.zip");

        ExtractionDocumentTextElement attachment = Assert.Single(extracted.EnumerateContent()
            .OfType<ExtractionDocumentTextElement>(), element => element.Role == "email-attachment");
        Assert.Contains("Attachment: invoice.bin", Text(attachment), StringComparison.Ordinal);
        const string attachmentPath = "outer.zip::report.eml!/invoice.bin";
        Assert.Equal(attachmentPath, attachment.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]);

        OfficeDocumentReadResult readerResult = Assert.IsType<OfficeDocumentReadResult>(extracted.RawRepresentation);
        readerResult.Blocks = readerResult.Blocks.Append(new OfficeDocumentBlock {
            Id = "parent-inventory",
            Kind = "email-attachment",
            Text = "Parent inventory records a separate status.",
            Location = new ReaderLocation { Path = attachmentPath, BlockAnchor = "parent-inventory" }
        }).ToArray();

        ExtractionDocumentTextElement[] withInventory = readerResult.ToExtractionDocument("outer.zip")
            .EnumerateContent().OfType<ExtractionDocumentTextElement>()
            .Where(element => element.Role == "email-attachment").ToArray();
        Assert.Equal(2, withInventory.Length);
        Assert.Single(withInventory, element => Text(element).Contains("Attachment: invoice.bin", StringComparison.Ordinal));
        var inventory = Assert.Single(withInventory, element => Text(element) == "Parent inventory records a separate status.");
        Assert.Equal(attachmentPath, inventory.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]);
    }

    [Fact]
    public async Task EmbeddedEmailImageAppearsOnceAndKeepsParentOnlyImages() {
        const string image = "R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=";
        string message = string.Join("\r\n", new[] {
            "MIME-Version: 1.0", "Subject: Cover", "Content-Type: multipart/mixed; boundary=outer",
            "", "--outer", "Content-Type: text/plain", "", "Cover letter.", "--outer",
            "Content-Type: image/gif", "Content-Disposition: attachment; filename=cover.gif",
            "Content-Transfer-Encoding: base64", "", image, "--outer",
            "Content-Type: message/rfc822", "Content-Disposition: attachment; filename=invoice.eml",
            "", "MIME-Version: 1.0", "Subject: Invoice", "Content-Type: multipart/mixed; boundary=inner",
            "", "--inner", "Content-Type: text/plain", "", "Invoice body.", "--inner",
            "Content-Type: image/gif", "Content-Disposition: attachment; filename=logo.gif",
            "Content-Transfer-Encoding: base64", "", image, "--inner--", "", "--outer--", ""
        });

        using var client = new OfficeIMODocumentExtractionClient(builder => builder.AddEmailHandlers());
        using var source = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(message));
        ExtractionDocument document = await client.ExtractAsync(source, "cover.eml", "message/rfc822");

        const string logoPath = "cover.eml!/invoice.eml!/logo.gif";
        ExtractionDocumentImageElement[] images = document.EnumerateContent().OfType<ExtractionDocumentImageElement>().ToArray();
        Assert.Equal(2, images.Length);
        Assert.Equal("cover.eml!/cover.gif", SourcePath(FindImage(images, "cover.gif")));
        Assert.Equal(logoPath, SourcePath(FindImage(images, "logo.gif")));

        OfficeDocumentReadResult native = Assert.IsType<OfficeDocumentReadResult>(document.RawRepresentation);
        OfficeDocumentAsset flattened = Assert.Single(native.Assets, asset => asset.FileName == "logo.gif");
        var inventory = new OfficeDocumentAsset {
            Id = flattened.Id,
            Kind = flattened.Kind,
            MediaType = flattened.MediaType,
            FileName = "inventory.gif",
            PayloadBytes = flattened.PayloadBytes,
            PayloadHash = flattened.PayloadHash,
            SourceObjectId = flattened.SourceObjectId,
            Location = new ReaderLocation { Path = logoPath, BlockAnchor = "parent-inventory-image" }
        };
        native.Assets = native.Assets.Select(asset => ReferenceEquals(asset, flattened) ? inventory : asset).ToArray();
        ExtractionDocumentImageElement[] withInventory = native.ToExtractionDocument("cover.eml")
            .EnumerateContent().OfType<ExtractionDocumentImageElement>().ToArray();
        Assert.Equal(3, withInventory.Length);
        Assert.Equal("cover.eml!/cover.gif", SourcePath(FindImage(withInventory, "cover.gif")));
        Assert.Equal(logoPath, SourcePath(FindImage(withInventory, "logo.gif")));
        Assert.Equal(logoPath, SourcePath(FindImage(withInventory, "inventory.gif")));

        static ExtractionDocumentImageElement FindImage(ExtractionDocumentImageElement[] items, string fileName) =>
            Assert.Single(items, item => item.Content?.AdditionalProperties?[OfficeIMOExtractionPropertyNames.AssetFileName] as string == fileName);

        static string SourcePath(ExtractionDocumentImageElement item) =>
            Assert.IsType<string>(item.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]);
    }

    [Fact]
    public async Task HtmlKeepsHeadingHierarchyListsAndTableHeaders() {
        const string html = "<html><head><title>Guide</title></head><body>" +
            "<h1>Guide</h1><p>Intro text.</p><h2>Steps</h2><ul><li>Open</li><li>Close</li></ul>" +
            "<table><tr><th>Name</th><th>Qty</th></tr><tr><td>Bolt</td><td>4</td></tr></table>" +
            "<img src=\"data:image/gif;base64,R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=\" alt=\"Dot\"/></body></html>";

        ExtractionDocument extracted = await ExtractAsync(System.Text.Encoding.UTF8.GetBytes(html), "guide.html");

        ExtractionDocumentSection guide = extracted.Sections.Single(section => section.Elements.FirstOrDefault() is ExtractionDocumentTextElement { Role: "heading" } heading && Text(heading) == "Guide");
        ExtractionDocumentSection steps = Assert.Single(guide.Elements.OfType<ExtractionDocumentSection>());
        Assert.Equal(2, Assert.IsType<ExtractionDocumentTextElement>(steps.Elements[0]).HeadingLevel);
        ExtractionDocumentSection list = Assert.Single(steps.Elements.OfType<ExtractionDocumentSection>());
        Assert.Equal(new[] { "- Open", "- Close" }, list.Elements.OfType<ExtractionDocumentTextElement>().Where(element => element.Role == "listItem").Select(Text).ToArray());
        // The reader also projects the table from its text chunk; only one table may come out.
        ExtractionDocumentTableElement table = Assert.Single(extracted.EnumerateContent().OfType<ExtractionDocumentTableElement>());
        Assert.Contains(table, steps.Elements);
        Assert.Equal("columnHeader", table.Cells[0, 0]!.Role);
        Assert.Equal("Name", Text(table.Cells[0, 0]!.Content!));
        Assert.Equal("Bolt", Text(table.Cells[1, 0]!.Content!));
        ExtractionDocumentImageElement image = Assert.Single(steps.Elements.OfType<ExtractionDocumentImageElement>());
        Assert.Equal("Dot", image.AlternativeText);
        Assert.DoesNotContain(extracted.EnumerateContent(), element => element is ExtractionDocumentTextElement { Role: "image" });
    }

    [Fact]
    public async Task HtmlAdjacentListsStaySeparate() {
        const string html = "<html><body><ul><li>a</li><li>b</li></ul><ul><li>c</li></ul></body></html>";

        ExtractionDocument extracted = await ExtractAsync(System.Text.Encoding.UTF8.GetBytes(html), "lists.html");

        ExtractionDocumentSection[] lists = Assert.Single(extracted.Sections).Elements.OfType<ExtractionDocumentSection>().ToArray();
        Assert.Equal(2, lists.Length);
        Assert.Equal(new[] { "- a", "- b" }, lists[0].Elements.Select(Text).ToArray());
        Assert.Equal(new[] { "- c" }, lists[1].Elements.Select(Text).ToArray());
    }

    [Fact]
    public async Task HtmlParagraphInsideAListItemKeepsItsNestedList() {
        const string html = "<html><body><ul><li><p>Parent</p><ul><li>Child</li></ul></li><li><p>Next</p></li></ul><p>After</p></body></html>";

        ExtractionDocument extracted = await ExtractAsync(System.Text.Encoding.UTF8.GetBytes(html), "loose.html");

        ExtractionDocumentSection root = Assert.Single(extracted.Sections);
        ExtractionDocumentSection list = Assert.IsType<ExtractionDocumentSection>(root.Elements[0]);
        Assert.Equal(new[] { "listItem", null, "listItem" }, list.Elements.Select(element => (element as ExtractionDocumentTextElement)?.Role).ToArray());
        ExtractionDocumentSection child = Assert.IsType<ExtractionDocumentSection>(list.Elements[1]);
        Assert.Equal("- Child", Text(Assert.IsType<ExtractionDocumentTextElement>(Assert.Single(child.Elements))));
        Assert.Equal("- Next", Text(list.Elements[2]));
        Assert.Equal("After", Text(Assert.IsType<ExtractionDocumentTextElement>(Assert.Single(root.Elements.Skip(1)))));
    }

    [Fact]
    public async Task HtmlLinksAreAttachedToTheirText() {
        const string html = "<html><body><p>See the <a href=\"https://example.test/pricing\">pricing page</a> for details.</p></body></html>";

        ExtractionDocument extracted = await ExtractAsync(System.Text.Encoding.UTF8.GetBytes(html), "links.html");

        var paragraph = Assert.IsType<TextContent>(Assert.Single(extracted.EnumerateContent()).Content);
        AssertLink(paragraph, "pricing page", "https://example.test/pricing");
    }

    [Fact]
    public async Task HtmlLinkNamedByItsLabelIsNotAttachedToOtherText() {
        const string html = "<html><body><p>Download: <a aria-label=\"Download\" href=\"https://example.test/guide\">Get the PDF</a></p></body></html>";

        ExtractionDocument extracted = await ExtractAsync(System.Text.Encoding.UTF8.GetBytes(html), "label.html");

        Assert.Null(Assert.Single(extracted.EnumerateContent()).Content!.Annotations);
        Assert.Single(Assert.IsType<List<Dictionary<string, object?>>>(extracted.Metadata[OfficeIMOExtractionPropertyNames.Links]));
    }

    [Fact]
    public async Task WordHyperlinksAreAttachedToTheirParagraph() {
        byte[] bytes;
        using (WordDocument document = WordDocument.Create()) {
            WordParagraph paragraph = document.AddParagraph("Read the ");
            paragraph.AddHyperLink("handbook", new Uri("https://example.test/handbook"));
            bytes = document.ToBytes();
        }

        ExtractionDocument extracted = await ExtractAsync(bytes, "links.docx");

        var paragraphText = Assert.IsType<TextContent>(Assert.Single(extracted.EnumerateContent(), element => Text(element).Contains("handbook")).Content);
        AssertLink(paragraphText, "handbook", "https://example.test/handbook");
    }

    [Fact]
    public async Task RtfNumberedItemsCarryTheirResolvedNumber() {
        RtfDocument rtf = RtfDocument.Create();
        RtfListLevel level = rtf.AddListDefinition(100, "Steps").AddLevel(RtfListKind.Decimal);
        level.StartAt = 3;
        rtf.AddListOverride(1, 100);
        rtf.AddParagraph("First").SetList(listId: 1, level: 0, kind: RtfListKind.Decimal);
        rtf.AddParagraph("Second").SetList(listId: 1, level: 0, kind: RtfListKind.Decimal);
        rtf.AddParagraph("Point").SetList(listId: 2, level: 0, kind: RtfListKind.Bullet);

        ExtractionDocument extracted = await ExtractAsync(System.Text.Encoding.UTF8.GetBytes(rtf.ToRtf()), "list.rtf");

        Assert.Equal(new[] { "3. First", "4. Second", "- Point" },
            extracted.EnumerateContent().OfType<ExtractionDocumentTextElement>().Where(element => element.Role == "listItem").Select(Text).ToArray());
    }

    [Fact]
    public async Task RtfListKeepsCountingThroughATable() {
        RtfDocument rtf = RtfDocument.Create();
        rtf.AddListDefinition(100, "Steps").AddLevel(RtfListKind.Decimal);
        rtf.AddListOverride(1, 100);
        rtf.AddParagraph("Before").SetList(listId: 1, level: 0, kind: RtfListKind.Decimal);
        rtf.AddTable(1, 1).Rows[0].Cells[0].AddParagraph("Inside").SetList(listId: 1, level: 0, kind: RtfListKind.Decimal);
        rtf.AddParagraph("After").SetList(listId: 1, level: 0, kind: RtfListKind.Decimal);

        ExtractionDocument extracted = await ExtractAsync(System.Text.Encoding.UTF8.GetBytes(rtf.ToRtf()), "table-list.rtf");

        Assert.Equal(new[] { "1. Before", "3. After" },
            extracted.EnumerateContent().OfType<ExtractionDocumentTextElement>().Where(element => element.Role == "listItem").Select(Text).ToArray());
    }

    [Fact]
    public async Task RtfHyperlinkIsMatchedOnItsDisplayTextNotItsScreenTip() {
        RtfDocument rtf = RtfDocument.Create();
        RtfParagraph paragraph = rtf.AddParagraph("Download: ");
        paragraph.AddField("HYPERLINK \"https://example.test/guide\" \\o \"Download\"").AddText("Get the PDF");

        ExtractionDocument extracted = await ExtractAsync(System.Text.Encoding.UTF8.GetBytes(rtf.ToRtf()), "link.rtf");

        var text = Assert.IsType<TextContent>(Assert.Single(extracted.EnumerateContent(), element => Text(element).Contains("Get the PDF")).Content);
        AssertLink(text, "Get the PDF", "https://example.test/guide");
    }

    internal static void AssertLink(TextContent text, string linkText, string uri) {
        AIAnnotation annotation = Assert.Single(text.Annotations!);
        var span = Assert.IsType<TextSpanAnnotatedRegion>(Assert.Single(annotation.AnnotatedRegions!));
        Assert.Equal(linkText, text.Text.Substring(span.StartIndex!.Value, span.EndIndex!.Value - span.StartIndex.Value));
        Assert.Equal("link", annotation.AdditionalProperties!["kind"]);
        Assert.Equal(uri, annotation.AdditionalProperties["uri"]);
    }

    [Fact]
    public async Task EpubChaptersBecomeSections() {
        ExtractionDocument extracted = await ExtractAsync(BuildEpub(), "book.epub");

        ExtractionDocumentTextElement[] headings = extracted.EnumerateContent().OfType<ExtractionDocumentTextElement>().Where(element => element.Role == "heading").ToArray();
        Assert.Equal(new[] { "One", "Two" }, headings.Select(Text).ToArray());
        Assert.Contains(extracted.EnumerateContent(), element => element is ExtractionDocumentTextElement && Text(element) == "Second chapter text.");
        Assert.Equal("Demo Book", extracted.Metadata["title"]);
    }

    [Fact]
    public async Task MediaTypeSelectsTheHandlerWhenTheIdentifierHasNoExtension() {
        byte[] bytes;
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("Uploaded body");
            bytes = document.ToBytes();
        }

        ExtractionDocument extracted = await ExtractAsync(bytes, "upload-42", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");

        Assert.Equal("upload-42", extracted.Identifier);
        Assert.Equal("Word", extracted.Metadata[OfficeIMOExtractionPropertyNames.InputKind]);
        Assert.Contains(extracted.EnumerateContent(), element => Text(element) == "Uploaded body");
    }

    internal static async Task<ExtractionDocument> ExtractAsync(byte[] bytes, string identifier, string? mediaType = null) {
        using var stream = new MemoryStream(bytes, writable: false);
        ExtractionDocument document = await Client.ExtractAsync(stream, identifier, mediaType ?? string.Empty);
        Assert.True(stream.CanRead, "The client must not dispose the caller's stream.");
        return document;
    }

    private static string ImagePath => Path.Combine(AppContext.BaseDirectory, "Images", "EvotecLogo.png");

    private static byte[] BuildEpub() {
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true)) {
            Write(archive, "mimetype", "application/epub+zip", CompressionLevel.NoCompression);
            Write(archive, "META-INF/container.xml",
                "<?xml version=\"1.0\"?><container version=\"1.0\" xmlns=\"urn:oasis:names:tc:opendocument:xmlns:container\">" +
                "<rootfiles><rootfile full-path=\"OEBPS/content.opf\" media-type=\"application/oebps-package+xml\"/></rootfiles></container>");
            Write(archive, "OEBPS/content.opf",
                "<?xml version=\"1.0\"?><package version=\"3.0\" unique-identifier=\"id\" xmlns=\"http://www.idpf.org/2007/opf\">" +
                "<metadata xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>Demo Book</dc:title><dc:language>en</dc:language><dc:identifier id=\"id\">book-1</dc:identifier></metadata>" +
                "<manifest><item id=\"nav\" href=\"nav.xhtml\" media-type=\"application/xhtml+xml\" properties=\"nav\"/>" +
                "<item id=\"ch1\" href=\"ch1.xhtml\" media-type=\"application/xhtml+xml\"/><item id=\"ch2\" href=\"ch2.xhtml\" media-type=\"application/xhtml+xml\"/></manifest>" +
                "<spine><itemref idref=\"ch1\"/><itemref idref=\"ch2\"/></spine></package>");
            Write(archive, "OEBPS/nav.xhtml",
                "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\" xmlns:epub=\"http://www.idpf.org/2007/ops\"><body><nav epub:type=\"toc\"><ol>" +
                "<li><a href=\"ch1.xhtml\">One</a></li><li><a href=\"ch2.xhtml\">Two</a></li></ol></nav></body></html>");
            Write(archive, "OEBPS/ch1.xhtml",
                "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>One</title></head><body><h1>One</h1><p>First chapter text.</p></body></html>");
            Write(archive, "OEBPS/ch2.xhtml",
                "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>Two</title></head><body><h1>Two</h1><p>Second chapter text.</p></body></html>");
        }
        return buffer.ToArray();
    }

    private static void Write(ZipArchive archive, string path, string content, CompressionLevel level = CompressionLevel.Optimal) {
        using Stream entry = archive.CreateEntry(path, level).Open();
        byte[] bytes = System.Text.Encoding.UTF8.GetBytes(content);
        entry.Write(bytes, 0, bytes.Length);
    }
}
