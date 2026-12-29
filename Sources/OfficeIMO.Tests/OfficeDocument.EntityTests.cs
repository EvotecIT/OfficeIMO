using System.IO.Compression;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using System.Text.Json;
using OfficeIMO.Entities;
using OfficeIMO.Word;

namespace OfficeIMO.Tests;

public sealed class OfficeDocumentEntityTests {
    [Theory]
    [InlineData("intact")]
    [InlineData("invalid-xhtml")]
    [InlineData("invalid-encoding")]
    public void EpubScanDistinguishesSkippedChaptersFromReadableText(string variant) {
        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".epub");
        try {
            using (var archive = ZipFile.Open(path, ZipArchiveMode.Create)) {
                void Add(string name, string text) {
                    using var writer = new StreamWriter(archive.CreateEntry(name, CompressionLevel.NoCompression).Open());
                    writer.Write(text);
                }
                Add("mimetype", "application/epub+zip");
                Add("META-INF/container.xml", "<container xmlns='urn:oasis:names:tc:opendocument:xmlns:container'><rootfiles>" +
                    "<rootfile full-path='book.opf' media-type='application/oebps-package+xml'/></rootfiles></container>");
                Add("book.opf", "<package xmlns='http://www.idpf.org/2007/opf' version='3.0'><manifest>" +
                    "<item id='contact' href='contact.xhtml' media-type='application/xhtml+xml'/></manifest>" +
                    "<spine><itemref idref='contact'/></spine></package>");
                using var chapter = archive.CreateEntry("contact.xhtml").Open();
                chapter.Write("<html xmlns='http://www.w3.org/1999/xhtml'><body><p>person@example.org</p>"u8);
                if (variant == "invalid-encoding") chapter.WriteByte(0xff);
                if (variant != "invalid-xhtml") chapter.Write("</body></html>"u8);
            }
            var report = OfficeDocument.InspectEntities(path);
            Assert.Equal(variant != "intact", report.Truncated);
            if (variant == "intact") Assert.Contains(report.Findings, item => item.Scheme == "EMAIL");
            else Assert.Empty(report.Findings);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void EmailScanReportsWhetherTheWordAttachmentWasReadable(bool corrupt) {
        string root = Directory.CreateTempSubdirectory().FullName;
        try {
            string attachment = Path.Combine(root, "notes.docx");
            using (var document = WordDocument.Create(attachment)) {
                document.AddParagraph("Meeting notes");
                document.Save();
            }
            string payload = corrupt ? "YnJva2Vu" : Convert.ToBase64String(File.ReadAllBytes(attachment), Base64FormattingOptions.InsertLineBreaks);
            string path = Path.Combine(root, "message.eml");
            File.WriteAllText(path, string.Join("\r\n", new[] {
                "Subject: Meeting", "MIME-Version: 1.0", "Content-Type: multipart/mixed; boundary=part", "",
                "--part", "Content-Type: text/plain", "", "PESEL: 44051401359", "--part",
                "Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                "Content-Disposition: attachment; filename=notes.docx", "Content-Transfer-Encoding: base64",
                "", payload, "--part--", ""
            }));
            var report = OfficeDocument.InspectEntities(path);
            Assert.Contains(report.Findings, finding => finding.Scheme == "PL.PESEL");
            Assert.Equal(corrupt, report.Truncated);
        } finally {
            Directory.Delete(root, true);
        }
    }

    [Fact]
    public void CorruptDjVuTextOnOnePageMakesTheBookScanIncomplete() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "DjVu", "reader-book.djvu");
        Assert.True(OfficeDocument.InspectEntities(path).Truncated);
    }

    [Theory]
    [InlineData(".docx")]
    [InlineData(".txt")]
    public void InspectionLocatesMailboxesWithoutDisclosingDocumentContent(string extension) {
        string root = Directory.CreateTempSubdirectory().FullName;
        try {
            string path = Path.Combine(root, "private-source" + extension);
            const string address = "confidential@example.org";
            const string text = "PrivateContext " + address + " https://example.org";
            if (extension == ".docx") {
                using var document = WordDocument.Create(path);
                document.AddParagraph(text);
                document.Save();
            } else {
                File.WriteAllText(path, text);
            }
            byte[] original = File.ReadAllBytes(path);
            var options = new EntityFinderOptions { Kinds = { EntityKind.Email } };
            var report = OfficeDocument.InspectEntities(path, options);
            Assert.False(report.Truncated);
            var finding = Assert.Single(report.Findings);
            Assert.Equal(EntityKind.Email.ToString(), finding.Kind);
            Assert.Equal(InternetSchemes.Email.Id, finding.Scheme);
            Assert.InRange(finding.Confidence, options.MinimumConfidence, 1d);
            var chunk = OfficeDocument.Inspect(path).Content!.Chunks[finding.ChunkIndex];
            Assert.Equal(address, chunk.Text.Substring(finding.Start, finding.Length));
            string json = JsonSerializer.Serialize(report);
            foreach (string secret in new[] { "confidential", "example.org", "PrivateContext", "private-source" }) {
                Assert.DoesNotContain(secret, json, StringComparison.OrdinalIgnoreCase);
            }
            Assert.Equal(original, File.ReadAllBytes(path));
        } finally {
            Directory.Delete(root, true);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OmittedSheetColumnsMakeAnEmptySearchIncomplete(bool embedded) {
        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".ods");
        try {
            using (var document = OdsDocument.Create()) {
                OdsSheet sheet = document.AddSheet("Contacts");
                sheet.Cell(0, 0).Text("Contact");
                sheet.Cell(1, 299).Text("confidential@example.org");
                document.Save(path);
            }
            if (embedded) {
                var pdf = PdfDocument.Create(new PdfCreateOptions().AddEmbeddedFile(new PdfEmbeddedFile("contacts.ods",
                    File.ReadAllBytes(path), "application/vnd.oasis.opendocument.spreadsheet")));
                pdf.AddParagraph("Cover");
                pdf.Save(path + ".pdf");
            }
            var report = OfficeDocument.InspectEntities(embedded ? path + ".pdf" : path, new EntityFinderOptions { Kinds = { EntityKind.Email } });
            Assert.Empty(report.Findings);
            Assert.True(report.Truncated);
        } finally {
            File.Delete(path + ".pdf");
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ContactInALongWordTableIsFound(bool embedded) {
        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".docx");
        try {
            using (var document = WordDocument.Create(path)) {
                var table = document.AddTable(202, 1);
                var rows = table.Rows;
                rows[0].Cells[0].Paragraphs[0].Text = "Contact";
                rows[201].Cells[0].Paragraphs[0].Text = "confidential@example.org";
                document.Save();
            }
            if (embedded) {
                var pdf = PdfDocument.Create(new PdfCreateOptions().AddEmbeddedFile(new PdfEmbeddedFile("contacts.docx",
                    File.ReadAllBytes(path), "application/vnd.openxmlformats-officedocument.wordprocessingml.document")));
                pdf.AddParagraph("Cover");
                pdf.Save(path + ".pdf");
            }
            var report = OfficeDocument.InspectEntities(embedded ? path + ".pdf" : path, new EntityFinderOptions { Kinds = { EntityKind.Email } });
            Assert.Single(report.Findings);
            Assert.False(report.Truncated);
        } finally {
            File.Delete(path + ".pdf");
            File.Delete(path);
        }
    }

    [Fact]
    public void UnreadablePdfAttachmentMakesTheScanIncomplete() {
        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".pdf");
        try {
            var pdf = PdfDocument.Create(new PdfCreateOptions().AddEmbeddedFile(new PdfEmbeddedFile("broken.docx",
                new byte[] { 0x50, 0x4b, 3, 4, 0 }, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")));
            pdf.AddParagraph("Cover");
            pdf.Save(path);
            var report = OfficeDocument.InspectEntities(path);
            Assert.True(report.Truncated);
            Assert.Empty(report.Findings);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void DroppedNotebookCellMakesAnEmptySearchIncomplete() {
        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".ipynb");
        try {
            string source = new string(' ', 1_000_000) + "confidential@example.org";
            var cell = new { cell_type = "markdown", metadata = new { }, source };
            File.WriteAllText(path, JsonSerializer.Serialize(new {
                nbformat = 4, nbformat_minor = 4, metadata = new { }, cells = new[] { cell }
            }));
            var report = OfficeDocument.InspectEntities(path);
            Assert.Empty(report.Findings);
            Assert.True(report.Truncated);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void LimitedSearchDoesNotClaimCompleteCoverage() {
        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".txt");
        try {
            File.WriteAllText(path, "Contact confidential@example.org");
            var report = OfficeDocument.InspectEntities(path, new EntityFinderOptions { MaxInputCharacters = 5 });
            Assert.True(report.Truncated);
            Assert.Empty(report.Findings);
            Assert.ThrowsAny<OperationCanceledException>(() => OfficeDocument.InspectEntities(path, cancellationToken: new CancellationToken(true)));
        } finally {
            File.Delete(path);
        }
    }
}
