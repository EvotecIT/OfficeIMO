using OfficeIMO.Email;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;
using System.IO.Compression;
using System.Text;

namespace OfficeIMO.Reader.Benchmarks.Comparison;

internal static class ReaderComparisonCorpus {
    private static readonly DateTime FixedPackageTimestamp =
        new DateTime(2026, 7, 15, 12, 0, 0, DateTimeKind.Utc);

    private const string TinyPngBase64 =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";

    public static IReadOnlyList<ReaderComparisonCase> Create() => new[] {
        CreateWord(),
        CreateExcel(),
        CreatePowerPoint(),
        CreatePdf(),
        CreateBrowserColumnPdf(),
        CreateWrappedTablePdf(),
        CreateHtml(),
        CreateMarkdown(),
        CreateCsv(),
        CreateJson(),
        CreateXml(),
        CreateYaml(),
        CreateMsg(),
        CreateEpub(),
        CreateZip(),
        CreateMalformedPdf()
    };

    private static ReaderComparisonCase CreateWord() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            document.AddParagraph("Evidence policy").Style = WordParagraphStyles.Heading1;
            document.AddParagraph("Policy portal: ")
                .AddHyperlink("Open policy portal", new Uri("https://example.com/policy"), new OfficeIMO.Word.WordHyperlinkOptions { ApplyStyle = true });
            document.AddParagraph("Footnote anchor")
                .AddFootNote("Footnote retention marker");
            WordTable table = document.AddTable(2, 2);
            table.RepeatHeaderRowAtTheTopOfEachPage = true;
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Control";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "Status";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "Retention marker";
            table.Rows[1].Cells[1].Paragraphs[0].Text = "Ready";
            document.AddParagraph("Word closing paragraph");
            document.Properties.Created = FixedPackageTimestamp;
            document.Properties.Modified = FixedPackageTimestamp;
            document.Save();
        }

        return Case("docx", "evidence-policy.docx", NormalizeOfficePackage(stream.ToArray()),
            Probe("heading", ReaderComparisonProbeKind.MarkdownHeading, "Evidence policy"),
            Probe(
                "link",
                ReaderComparisonProbeKind.MarkdownLink,
                "Open policy portal",
                "https://example.com/policy"),
            Probe("footnote", ReaderComparisonProbeKind.ContainsText, "Footnote retention marker"),
            Probe("table-text", ReaderComparisonProbeKind.MarkdownTable, "Retention marker"),
            Cell("control-status", "Retention marker", "Status", "Ready"),
            Probe("rich-link", ReaderComparisonProbeKind.RichLink),
            Order("body-order", ReaderComparisonProbeKind.ContentOrder,
                "Evidence policy", "Footnote anchor", "Retention marker", "Word closing paragraph"));
    }

    private static ReaderComparisonCase CreateExcel() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-reader-evidence-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Evidence");
                sheet.Cell(1, 1).Value("Control");
                sheet.Cell(1, 2).Value("Owner");
                sheet.Cell(1, 3).Value("Status");
                sheet.Cell(2, 1).Value("Spreadsheet retention marker");
                sheet.Cell(2, 2).Value("Reader team");
                sheet.Cell(2, 3).Value("Ready");
                sheet.Cell(3, 1).Value("Budget approval marker");
                sheet.Cell(3, 2).Value("Finance team");
                sheet.Cell(3, 3).Value("Pending");
                sheet.AddTable("A1:C3", name: "EvidenceRecords");
                document.Properties.Created = FixedPackageTimestamp;
                document.Properties.Modified = FixedPackageTimestamp;
                document.Save();
            }

            return Case("xlsx", "evidence-workbook.xlsx", NormalizeOfficePackage(File.ReadAllBytes(path)),
                Probe("table-text", ReaderComparisonProbeKind.ContainsText, "Spreadsheet retention marker"),
                Probe("markdown-table", ReaderComparisonProbeKind.MarkdownTable, "Spreadsheet retention marker"),
                Cell("retention-owner", "Spreadsheet retention marker", "Owner", "Reader team",
                    new ReaderLocation { Sheet = "Evidence", A1Range = "A1:C3" }),
                Cell("budget-status", "Budget approval marker", "Status", "Pending"));
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    private static ReaderComparisonCase CreatePowerPoint() {
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox text = slide.AddTextBox("Quarterly evidence");
            text.AddBullet("Presentation list marker");
            PowerPointTable table = slide.AddTable(2, 2);
            table.HeaderRow = true;
            table.GetCell(0, 0).Text = "Measure";
            table.GetCell(0, 1).Text = "Value";
            table.GetCell(1, 0).Text = "Presentation table marker";
            table.GetCell(1, 1).Text = "42";
            using var image = new MemoryStream(Convert.FromBase64String(TinyPngBase64));
            slide.AddImage(image, OfficeIMO.OfficeImageFormat.Png);
            slide.Notes.Text = "Presenter notes retention marker";
            PowerPointSlide nextSlide = presentation.AddSlide();
            nextSlide.AddTextBox("Second slide marker");
            presentation.Save();
            presentation.Properties.Created = FixedPackageTimestamp;
            presentation.Properties.Modified = FixedPackageTimestamp;
        }

        return Case("pptx", "evidence-deck.pptx", NormalizeOfficePackage(stream.ToArray()),
            Probe("title", ReaderComparisonProbeKind.ContainsText, "Quarterly evidence"),
            Probe("list", ReaderComparisonProbeKind.ListItem, "Presentation list marker"),
            Probe("table", ReaderComparisonProbeKind.MarkdownTable, "Presentation table marker"),
            Probe("notes", ReaderComparisonProbeKind.ContainsText, "Presenter notes retention marker"),
            Cell("reported-value", "Presentation table marker", "Value", "42"),
            Probe("rich-asset", ReaderComparisonProbeKind.RichAsset),
            Source("second-slide-location", "Second slide marker", new ReaderLocation { Slide = 2 }));
    }

    private static ReaderComparisonCase CreatePdf() {
        PdfDocument document = PdfDocument.Create(pdf => pdf.Content(content => content
            .H1("PDF evidence heading")
            .Paragraph(value => value.AddText("PDF first-page retention marker."))
            .PageBreak()
            .H1("PDF second page")
            .Paragraph(value => value.AddText("PDF second-page retention marker."))));

        return Case("pdf", "evidence-report.pdf", document.ToBytes(),
            Probe("heading", ReaderComparisonProbeKind.MarkdownHeading, "PDF evidence heading"),
            Probe("page-two", ReaderComparisonProbeKind.ContainsText, "PDF second-page retention marker"),
            Source("first-page-citation", "PDF first-page retention marker.", new ReaderLocation { Page = 1 }),
            Source("second-page-citation", "PDF second-page retention marker.", new ReaderLocation { Page = 2 }));
    }

    private static ReaderComparisonCase CreateBrowserColumnPdf() {
        const string fileName = "browser-columns.pdf";
        string[] paragraphs = Enumerable.Range(1, 9).Select(number =>
            $"Para{number} begins here and continues with enough ordinary words so that it wraps over several lines inside its column for testing.").ToArray();
        return new ReaderComparisonCase("pdf-browser-columns", fileName, ReadPdfFixture(fileName), new[] {
            Order("complete-markdown-paragraphs-in-column-order", ReaderComparisonProbeKind.MarkdownOrder, paragraphs),
            Order("complete-native-paragraphs-in-column-order", ReaderComparisonProbeKind.ContentOrder, paragraphs)
        }, "Microsoft Edge print-to-PDF");
    }

    private static ReaderComparisonCase CreateWrappedTablePdf() {
        const string fileName = "word-themed-report.pdf";
        return new ReaderComparisonCase("pdf-wrapped-tables", fileName, ReadPdfFixture(fileName), new[] {
            Cell("revenue-total-q2", "Total", "Q2 revenue", "$12,602,400", new ReaderLocation { Page = 1 }),
            Cell("revenue-total-empty-owner", "Total", "Owner", "", new ReaderLocation { Page = 1 }),
            Cell("wrapped-risk-mitigation", "R-02", "Mitigation", "Hedge 60% of forecast exposure on a rolling basis",
                new ReaderLocation { Page = 1 })
        }, "OfficeIMO Word-to-PDF frozen regression fixture");
    }

    private static byte[] ReadPdfFixture(string fileName) {
        using Stream stream = typeof(ReaderComparisonCorpus).Assembly.GetManifestResourceStream("ReaderEvidence." + fileName)
            ?? throw new InvalidOperationException($"Reader evidence fixture '{fileName}' is missing.");
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    private static ReaderComparisonCase CreateHtml() {
        string html = "<!doctype html><html><head><title>Evidence article</title></head><body>" +
            "<h1>HTML evidence heading</h1>" +
            "<ul><li>HTML list retention marker</li></ul>" +
            "<table><thead><tr><th>Control</th><th>Status</th></tr></thead>" +
            "<tbody><tr><td>HTML table retention marker</td><td>Ready</td></tr></tbody></table>" +
            "<p><a href=\"https://example.com/html\">HTML link marker</a></p>" +
            "<img alt=\"HTML image marker\" src=\"data:image/png;base64," + TinyPngBase64 + "\">" +
            "</body></html>";

        return Case("html", "evidence-article.html", Encoding.UTF8.GetBytes(html),
            Probe("heading", ReaderComparisonProbeKind.MarkdownHeading, "HTML evidence heading"),
            Probe("list", ReaderComparisonProbeKind.ListItem, "HTML list retention marker"),
            Probe("table", ReaderComparisonProbeKind.MarkdownTable, "HTML table retention marker"),
            Probe(
                "link",
                ReaderComparisonProbeKind.MarkdownLink,
                "HTML link marker",
                "https://example.com/html"),
            Probe(
                "image",
                ReaderComparisonProbeKind.MarkdownImage,
                "HTML image marker",
                "data:image/png;base64,"),
            Cell("control-status", "HTML table retention marker", "Status", "Ready"),
            Probe("rich-link", ReaderComparisonProbeKind.RichLink));
    }

    private static ReaderComparisonCase CreateMarkdown() {
        const string sourceName = "handbook.md";
        return Case("markdown", sourceName, Encoding.UTF8.GetBytes(BuildMarkdownBenchmark()),
            Probe("heading", ReaderComparisonProbeKind.MarkdownHeading, "Reader benchmark handbook"),
            Probe("last-section", ReaderComparisonProbeKind.ContainsText, "Section 80"),
            Probe("table", ReaderComparisonProbeKind.MarkdownTable, "Item 5"),
            Probe("rich-table", ReaderComparisonProbeKind.RichTable),
            Source("last-section-location", "stable citations, and bounded processing notes for item 80.",
                new ReaderLocation { Path = sourceName, HeadingPath = "Reader benchmark handbook > Section 80" }));
    }

    internal static string BuildMarkdownBenchmark() {
        var builder = new StringBuilder();
        builder.Append("# Reader benchmark handbook\n");
        for (int section = 1; section <= 80; section++) {
            builder.Append('\n');
            builder.Append("## Section ").Append(section).Append('\n');
            builder.Append('\n');
            builder.Append("This representative section contains document ingestion guidance, stable citations, and bounded processing notes for item ")
                .Append(section).Append(".\n");
            builder.Append('\n');
            builder.Append("| Name | Value | Status |\n");
            builder.Append("| --- | ---: | --- |\n");
            for (int row = 1; row <= 5; row++) {
                builder.Append("| Item ").Append(row).Append(" | ").Append(section * row).Append(" | Ready |\n");
            }
        }
        return builder.ToString();
    }

    private static ReaderComparisonCase CreateCsv() {
        const string csv = "Control,Owner,Status\nCSV retention marker,Reader team,Ready\n";
        return Case("csv", "evidence-records.csv", Encoding.UTF8.GetBytes(csv),
            Probe("table", ReaderComparisonProbeKind.MarkdownTable, "CSV retention marker"),
            Cell("record-owner", "CSV retention marker", "Owner", "Reader team",
                new ReaderLocation { Path = "evidence-records.csv" }));
    }

    private static ReaderComparisonCase CreateJson() {
        var json = new StringBuilder(96_000);
        json.Append("{\"records\":[");
        for (var index = 0; index < 1_200; index++) {
            if (index > 0) json.Append(',');
            json.Append("{\"name\":\"JSON retention marker ")
                .Append(index)
                .Append("\",\"value\":")
                .Append(index)
                .Append('}');
        }
        json.Append("]}");

        return Case("json", "evidence-records.json", Encoding.UTF8.GetBytes(json.ToString()),
            Probe("last-record", ReaderComparisonProbeKind.ContainsText, "JSON retention marker 1199"),
            Probe("rich-table", ReaderComparisonProbeKind.RichTable),
            Probe("path-location", ReaderComparisonProbeKind.LocationPath, "evidence-records.json"));
    }

    private static ReaderComparisonCase CreateXml() {
        var xml = new StringBuilder(112_000);
        xml.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?><records>");
        for (var index = 0; index < 1_200; index++) {
            xml.Append("<record><name>XML retention marker ")
                .Append(index)
                .Append("</name><value>")
                .Append(index)
                .Append("</value></record>");
        }
        xml.Append("</records>");

        return Case("xml", "evidence-records.xml", Encoding.UTF8.GetBytes(xml.ToString()),
            Probe("last-record", ReaderComparisonProbeKind.ContainsText, "XML retention marker 1199"),
            Probe("rich-table", ReaderComparisonProbeKind.RichTable),
            Probe("path-location", ReaderComparisonProbeKind.LocationPath, "evidence-records.xml"));
    }

    private static ReaderComparisonCase CreateYaml() {
        var yaml = new StringBuilder(80_000);
        yaml.Append("records:\n");
        for (var index = 0; index < 1_200; index++) {
            yaml.Append("  - name: YAML retention marker ")
                .Append(index)
                .Append("\n    value: ")
                .Append(index)
                .Append('\n');
        }

        return Case("yaml", "evidence-records.yaml", Encoding.UTF8.GetBytes(yaml.ToString()),
            Probe("last-record", ReaderComparisonProbeKind.ContainsText, "YAML retention marker 1199"),
            Probe("rich-table", ReaderComparisonProbeKind.RichTable),
            Probe("path-location", ReaderComparisonProbeKind.LocationPath, "evidence-records.yaml"));
    }

    private static ReaderComparisonCase CreateMsg() {
        var message = new EmailDocument {
            Format = EmailFileFormat.OutlookMsg,
            Subject = "MSG evidence subject",
            From = new EmailAddress("sender@example.com", "Evidence Sender"),
            Date = new DateTimeOffset(2026, 7, 15, 12, 0, 0, TimeSpan.Zero)
        };
        message.Body.Text = "MSG body retention marker";
        message.Recipients.Add(new EmailRecipient(
            EmailRecipientKind.To,
            new EmailAddress("reader@example.com", "Reader Recipient")));
        message.Attachments.Add(new EmailAttachment {
            FileName = "evidence.txt",
            ContentType = "text/plain",
            Content = Encoding.UTF8.GetBytes("MSG attachment retention marker"),
            Length = "MSG attachment retention marker".Length
        });
        byte[] bytes = new EmailDocumentWriter().ToBytes(message, EmailFileFormat.OutlookMsg);

        return Case("msg", "evidence-message.msg", bytes,
            Probe("subject", ReaderComparisonProbeKind.ContainsText, "MSG evidence subject"),
            Probe("body", ReaderComparisonProbeKind.ContainsText, "MSG body retention marker"),
            Probe("attachment-name", ReaderComparisonProbeKind.ContainsText, "evidence.txt"),
            Probe("attachment-content", ReaderComparisonProbeKind.ContainsText, "MSG attachment retention marker"),
            Probe("rich-asset", ReaderComparisonProbeKind.RichAsset),
            Probe("path-location", ReaderComparisonProbeKind.LocationPath, "evidence-message.msg"));
    }

    private static ReaderComparisonCase CreateEpub() {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            WriteEntry(archive, "mimetype", "application/epub+zip", CompressionLevel.NoCompression);
            WriteEntry(archive, "META-INF/container.xml",
                "<?xml version=\"1.0\"?><container xmlns=\"urn:oasis:names:tc:opendocument:xmlns:container\"><rootfiles>" +
                "<rootfile full-path=\"OEBPS/content.opf\" media-type=\"application/oebps-package+xml\"/>" +
                "</rootfiles></container>");
            WriteEntry(archive, "OEBPS/content.opf",
                "<?xml version=\"1.0\"?><package version=\"3.0\" unique-identifier=\"book-id\" xmlns=\"http://www.idpf.org/2007/opf\">" +
                "<metadata xmlns:dc=\"http://purl.org/dc/elements/1.1/\">" +
                "<dc:identifier id=\"book-id\">urn:uuid:3f454ae1-3bd5-4ea3-b9b4-8e9c43db295e</dc:identifier>" +
                "<dc:title>Evidence book</dc:title><dc:language>en</dc:language></metadata>" +
                "<manifest><item id=\"chapter\" href=\"chapter.xhtml\" media-type=\"application/xhtml+xml\"/>" +
                "<item id=\"nav\" href=\"nav.xhtml\" media-type=\"application/xhtml+xml\" properties=\"nav\"/></manifest>" +
                "<spine><itemref idref=\"chapter\"/></spine></package>");
            WriteEntry(archive, "OEBPS/nav.xhtml",
                "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\" " +
                "xmlns:epub=\"http://www.idpf.org/2007/ops\"><head><title>Contents</title></head>" +
                "<body><nav epub:type=\"toc\"><ol><li><a href=\"chapter.xhtml\">Evidence</a></li></ol></nav></body></html>");
            WriteEntry(archive, "OEBPS/chapter.xhtml",
                "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\"><body>" +
                "<h1>EPUB evidence heading</h1><ul><li>EPUB list retention marker</li></ul>" +
                "<p><a href=\"https://example.com/epub\">EPUB link marker</a></p></body></html>");
        }

        return Case("epub", "evidence-book.epub", stream.ToArray(),
            Probe("heading", ReaderComparisonProbeKind.MarkdownHeading, "EPUB evidence heading"),
            Probe("list", ReaderComparisonProbeKind.ListItem, "EPUB list retention marker"),
            Probe(
                "link",
                ReaderComparisonProbeKind.MarkdownLink,
                "EPUB link marker",
                "https://example.com/epub"),
            Probe("path-location", ReaderComparisonProbeKind.LocationPath, "OEBPS/chapter.xhtml"));
    }

    private static ReaderComparisonCase CreateZip() {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            WriteEntry(archive, "docs/evidence.md",
                "# ZIP evidence heading\n\n- ZIP list retention marker\n\n" +
                "[ZIP link marker](https://example.com/zip)\n");
            WriteEntry(archive, "docs/data.csv", "Control,Status\nZIP nested table marker,Ready\n");
        }

        return Case("zip", "evidence-archive.zip", stream.ToArray(),
            Probe("heading", ReaderComparisonProbeKind.MarkdownHeading, "ZIP evidence heading"),
            Probe("list", ReaderComparisonProbeKind.ListItem, "ZIP list retention marker"),
            Probe(
                "link",
                ReaderComparisonProbeKind.MarkdownLink,
                "ZIP link marker",
                "https://example.com/zip"),
            Probe("nested-table", ReaderComparisonProbeKind.ContainsText, "ZIP nested table marker"),
            Source("nested-member-location", "ZIP list retention marker",
                new ReaderLocation { Path = "evidence-archive.zip::docs/evidence.md" }),
            Cell("nested-table-status", "ZIP nested table marker", "Status", "Ready",
                new ReaderLocation { Path = "evidence-archive.zip::docs/data.csv" }));
    }

    private static ReaderComparisonCase CreateMalformedPdf() => Case(
        "malformed-pdf",
        "malformed.pdf",
        Encoding.ASCII.GetBytes("%PDF-1.7\nnot-a-valid-pdf"),
        Probe("rejected", ReaderComparisonProbeKind.RejectsMalformedInput));

    private static ReaderComparisonProbe Cell(
        string id, string rowKey, string column, string value, ReaderLocation? location = null) =>
        new ReaderComparisonProbe(id, ReaderComparisonProbeKind.TableCell,
            expectedCell: new ReaderComparisonCell(rowKey, column, value), expectedLocation: location);

    private static ReaderComparisonProbe Source(string id, string text, ReaderLocation location) =>
        new ReaderComparisonProbe(id, ReaderComparisonProbeKind.SourceContent, text, expectedLocation: location);

    private static ReaderComparisonProbe Order(string id, ReaderComparisonProbeKind kind, params string[] markers) =>
        new ReaderComparisonProbe(id, kind, orderedMarkers: markers);

    private static ReaderComparisonCase Case(
        string id,
        string sourceName,
        byte[] bytes,
        params ReaderComparisonProbe[] probes) => new ReaderComparisonCase(id, sourceName, bytes, probes);

    private static ReaderComparisonProbe Probe(
        string id,
        ReaderComparisonProbeKind kind,
        string marker = "",
        string expectedTarget = "") => new ReaderComparisonProbe(id, kind, marker, expectedTarget);

    private static byte[] NormalizeOfficePackage(byte[] packageBytes) =>
        ReaderComparisonPackageNormalizer.Normalize(
            packageBytes,
            new DateTimeOffset(FixedPackageTimestamp));

    private static void WriteEntry(
        ZipArchive archive,
        string path,
        string content,
        CompressionLevel compressionLevel = CompressionLevel.Optimal) {
        ZipArchiveEntry entry = archive.CreateEntry(path, compressionLevel);
        entry.LastWriteTime = new DateTimeOffset(FixedPackageTimestamp);
        using Stream entryStream = entry.Open();
        using var writer = new StreamWriter(entryStream, new UTF8Encoding(false));
        writer.Write(content);
    }
}
