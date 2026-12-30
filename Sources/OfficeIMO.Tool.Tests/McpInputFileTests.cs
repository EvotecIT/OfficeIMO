using OfficeIMO.Access;
using OfficeIMO.Email.Data;
using OfficeIMO.OneNote;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.OneNote;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Word;
using OfficeIMO.Workflows;
using System.IO.Compression;
using System.Text.Json;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class McpInputFileTests {
    [Fact]
    public async Task EnginesReadTheFileThatTheHostOpenedAndNotThePathAgain() {
        string root = Directory.CreateTempSubdirectory("officeimo-mcp-input-").FullName;
        string opened = Directory.CreateDirectory(Path.Combine(root, "opened")).FullName;
        // The named files hold something else, so a second open by path fails or changes the result.
        string Named(string name) {
            string path = Path.Combine(root, name);
            File.WriteAllText(path, "not the opened file");
            return path;
        }
        FileStream Open(string path) => File.OpenRead(Path.Combine(opened, Path.GetFileName(path)));
        try {
            using (var letter = WordDocument.Create(Path.Combine(opened, "letter.docx"))) {
                letter.AddParagraph("Opened letter");
                letter.Save();
            }
            File.WriteAllText(Path.Combine(opened, "day.ics"), "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Example//EN\r\nBEGIN:VEVENT\r\nUID:1\r\nDTSTAMP:20260101T000000Z\r\nDTSTART:20260101T100000Z\r\nSUMMARY:Opened\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");
            File.WriteAllText(Path.Combine(opened, "mail.mbox"), "From a@example.com Thu Jan  1 00:00:00 2026\nFrom: a@example.com\nSubject: Opened\n\nHello\n");
            using (AccessDocument database = AccessDocument.Create()) {
                database.Tables.Add("Opened").Columns.Add("Id", AccessDataType.Int32);
                database.Save(Path.Combine(opened, "data.accdb"));
            }
            string letterPath = Named("letter.docx"), calendar = Named("day.ics"), mail = Named("mail.mbox"), data = Named("data.accdb");

            Assert.Contains("Opened letter", (await new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build().ReadDocumentAsync(letterPath, new ReaderOptions { OpenFile = Open })).Markdown);
            Assert.Equal("Word", OfficeDocument.InspectAccessibility(letterPath, null, Open, default).Format);
            Assert.Equal(letterPath, OfficeDocument.InspectHiddenData(letterPath, Open).Path);
            string cleaned = Path.Combine(root, "cleaned.docx");
            OfficeDocument.RemoveHiddenData(letterPath, cleaned, Open, null, OfficeSignatureMutationPolicy.BlockSave);
            using (var result = WordDocument.Load(cleaned)) Assert.Contains(result.Paragraphs, p => p.Text == "Opened letter");

            using (EmailDataArtifact artifact = EmailDataArtifact.Open(calendar, null, Open, default)) {
                Assert.Equal(EmailDataArtifactKind.Calendar, artifact.Kind);
                Assert.Equal(calendar, artifact.Calendar!.FilePath);
            }
            using (EmailDataArtifact artifact = EmailDataArtifact.Open(mail, null, Open, default))
                Assert.Single(artifact.Store!.EnumerateItems());
            using (AccessDocument database = await AccessDocument.LoadAsync(data, null, Open, default))
                Assert.Equal("Opened", Assert.Single(database.Tables).Name);

            string pdf = Path.Combine(root, "letter.pdf");
            var runner = new OfficeWorkflowRunner();
            OfficeWorkflowResult converted = await runner.RunAsync(new OfficeWorkflowRequest {
                InputPath = letterPath, OpenLocalInput = Open, OutputPath = pdf, Operation = OfficeWorkflowOperation.Convert,
                ConversionRouteId = OfficeWorkflowCatalog.Find(".docx", ".pdf", runner.ConversionRoutes)!.Id
            });
            Assert.True(File.Exists(pdf), converted.Summary);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData("bundle.zip")]
    [InlineData("Open Notebook.onetoc2")]
    [InlineData("book.epub")]
    [InlineData("mail.eml")]
    [InlineData("page.html")]
    [InlineData("table.csv")]
    [InlineData("data.json")]
    [InlineData("data.toml")]
    [InlineData("data.yaml")]
    [InlineData("data.xml")]
    [InlineData("letter.rtf")]
    public async Task ReadingAnOpenedFileGivesTheResultOfReadingItsPath(string name) {
        // The tools resolve links in a path before they read it.
        string root = OfficeImoToolPathSafety.ResolveExistingLinks(Directory.CreateTempSubdirectory("officeimo-mcp-read-").FullName);
        string folder = Path.Combine(root, "notebook"), path = Path.Combine(folder, name);
        try {
            var notebook = OneNoteNotebook.Create();
            var page = new OneNotePage { Title = "Plan" };
            var section = OneNoteSection.Create().Name("Work");
            section.AddPage(page);
            notebook.AddSection(section);
            notebook.SaveToDirectory(folder);
            using (ZipArchive zip = ZipFile.Open(Path.Combine(folder, "bundle.zip"), ZipArchiveMode.Create))
            using (var writer = new StreamWriter(zip.CreateEntry("notes.txt").Open())) writer.Write("Inside the archive");
            using (ZipArchive book = ZipFile.Open(Path.Combine(folder, "book.epub"), ZipArchiveMode.Create)) {
                foreach ((string entry, string content) in new[] {
                    ("mimetype", "application/epub+zip"),
                    ("META-INF/container.xml", "<container version=\"1.0\" xmlns=\"urn:oasis:names:tc:opendocument:xmlns:container\"><rootfiles><rootfile full-path=\"book.opf\" media-type=\"application/oebps-package+xml\"/></rootfiles></container>"),
                    ("book.opf", "<package version=\"3.0\" xmlns=\"http://www.idpf.org/2007/opf\"><manifest><item id=\"c\" href=\"Ch1.xhtml\" media-type=\"application/xhtml+xml\"/></manifest><spine><itemref idref=\"c\"/></spine></package>"),
                    ("Ch1.xhtml", "<html xmlns=\"http://www.w3.org/1999/xhtml\"><body><h1>One</h1><p>Chapter text</p></body></html>")
                }) {
                    using var part = new StreamWriter(book.CreateEntry(entry).Open());
                    part.Write(content);
                }
            }
            File.WriteAllText(Path.Combine(folder, "mail.eml"), "From: a@example.com\r\nSubject: Plan\r\n\r\nHello\r\n");
            File.WriteAllText(Path.Combine(folder, "page.html"), "<h1>Plan</h1><p>Text</p><table><tr><th>A</th></tr><tr><td>1</td></tr></table>");
            File.WriteAllText(Path.Combine(folder, "table.csv"), "A,B\n1,2\n");
            File.WriteAllText(Path.Combine(folder, "data.json"), "{\"a\":1}");
            File.WriteAllText(Path.Combine(folder, "data.toml"), "a = 1\n");
            File.WriteAllText(Path.Combine(folder, "data.yaml"), "a: 1\n");
            File.WriteAllText(Path.Combine(folder, "data.xml"), "<a><b>1</b></a>");
            File.WriteAllText(Path.Combine(folder, "letter.rtf"), @"{\rtf1 Hello}");

            OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers(new ReaderAllOptions {
                OneNote = new ReaderOneNoteOptions { AllowTableOfContentsSiblingFileReads = true }
            }).Build();
            var policy = new AgentPathPolicy([root]);
            var openedFiles = new List<string>();
            OfficeDocumentReadResult byPath = await reader.ReadDocumentAsync(path);
            OfficeDocumentReadResult opened = await reader.ReadDocumentAsync(path, new ReaderOptions {
                OpenFile = file => { openedFiles.Add(Path.GetFileName(file)); return policy.OpenSharedFile(file); }
            });

            Assert.NotEmpty(byPath.Chunks);
            Assert.Equal(JsonSerializer.Serialize(byPath), JsonSerializer.Serialize(opened));
            // Bytes named by the full path are the same source. Email keeps the case of a name that is not a file.
            if (name != "mail.eml") {
                OfficeDocumentReadResult bytes = reader.ReadDocument(File.ReadAllBytes(path), path.Replace('\\', '/'));
                Assert.Equal((byPath.Source.SourceId, byPath.Source.SourceHash), (bytes.Source.SourceId, bytes.Source.SourceHash));
            }
            // Sections that the notebook file names are opened the same way.
            if (name.EndsWith(".onetoc2", StringComparison.Ordinal)) Assert.Contains("Work.one", openedFiles);
            else Assert.Equal([name], openedFiles);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }
}
