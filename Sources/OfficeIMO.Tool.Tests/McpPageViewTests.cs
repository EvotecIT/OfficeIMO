using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Tool.Commands.Reader;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class McpPageViewTests {
    [Fact]
    public async Task ClientReceivesPicturesOfPagesSlidesAndWorksheetsAndNoFileIsWritten() {
        string root = Directory.CreateTempSubdirectory("officeimo-mcp-view-").FullName;
        string allowed = Directory.CreateDirectory(Path.Combine(root, "allowed")).FullName;
        string File(string name) => Path.Combine(allowed, name);
        try {
            PdfDocument.Create(d => {
                d.Page(p => p.Size(OfficeLength.Points(200), OfficeLength.Points(100)).Margin(OfficeLength.Points(10)).Content(c => c.Item(i => i.Paragraph(t => t.AddText("Small page")))));
                d.Page(p => p.Size(OfficeLength.Points(7200), OfficeLength.Points(3600)).Content(c => c.Item(i => i.Paragraph(t => t.AddText("Poster")))));
                d.Page(p => p.Size(OfficeLength.Points(800), OfficeLength.Points(800)).Margin(OfficeLength.Points(10))
                    .Content(c => c.Item(i => i.Image(NoisePng(1200), OfficeLength.Points(760), OfficeLength.Points(760)))));
            }).Save(File("pages.pdf"));
            using (PowerPointDocument deck = PowerPointDocument.Create(File("deck.pptx"))) {
                deck.AddSlide().AddTextBox("First slide");
                deck.AddSlide().AddTextBox("Second slide");
                deck.Save();
            }
            using (ExcelDocument book = ExcelDocument.Create(File("book.xlsx"))) {
                book.AddSheet("Empty").Cell(1, 1).Value("Nothing here");
                ExcelSheet sales = book.AddSheet("Sales");
                for (int row = 1; row <= 400; row++) sales.Cell(row, 1).Value("Region " + row);
                book.Save();
            }
            using (var letter = WordDocument.Create(File("letter.docx"))) {
                letter.AddParagraph("First page");
                letter.AddPageBreak();
                letter.AddParagraph("Second page");
                letter.Save();
            }
            System.IO.File.WriteAllText(File("note.rtf"), @"{\rtf1\ansi First page{\pict\pngblip\picwgoal300\pichgoal300 00ff}\page Second page\par}");
            using (OdtDocument text = OdtDocument.Create()) {
                text.AddParagraph("Open text");
                text.Save(File("text.odt"));
            }
            System.IO.File.WriteAllText(File("mail.eml"), "From: sam@example.com\r\nTo: kim@example.com\r\nSubject: Offer\r\n\r\nPlease look at page two.\r\n");
            System.IO.File.Copy(File("pages.pdf"), Path.Combine(root, "outside.pdf"));
            string[] before = Directory.GetFileSystemEntries(root, "*", SearchOption.AllDirectories);

            var options = new StdioClientTransportOptions {
                Name = "officeimo-view-test", Command = "dotnet", WorkingDirectory = allowed,
                Arguments = [typeof(OfficeImoToolApp).Assembly.Location, "mcp", "serve", "--stdio"],
                EnvironmentVariables = new Dictionary<string, string?> { [AgentPathPolicy.AllowedRootsEnvironmentVariable] = allowed }
            };
            using var timeout = new CancellationTokenSource(TimeSpan.FromMinutes(3));
            await using (McpTestServer server = await McpTestServer.StartAsync(options, timeout.Token)) {
                async Task<CallToolResult> Call(string path, string page, string? range = null) =>
                    await server.Client.CallToolAsync("officeimo_view_page", new Dictionary<string, object?> {
                        ["path"] = path, ["page"] = page, ["range"] = range
                    }, cancellationToken: timeout.Token);
                async Task<(string Text, OfficeImageInfo Picture)> View(string name, string page, string? range = null) {
                    CallToolResult result = await Call(File(name), page, range);
                    string text = Text(result);
                    Assert.False(result.IsError == true, text);
                    var image = Assert.Single(result.Content.OfType<ImageContentBlock>());
                    Assert.Equal("image/png", image.MimeType);
                    byte[] bytes = image.DecodedData.ToArray();
                    Assert.InRange(bytes.Length, 1, OfficeImoAgentService.MaximumPageViewBytes);
                    Assert.True(OfficeImageReader.TryValidateContent(bytes, ".png", out OfficeImageInfo picture));
                    return (text, picture);
                }

                var tool = (await server.Client.ListToolsAsync(cancellationToken: timeout.Token)).Single(item => item.Name == "officeimo_view_page");
                Assert.True(tool.ProtocolTool.Annotations?.ReadOnlyHint);

                var small = await View("pages.pdf", "1");
                Assert.StartsWith("Page 1 of 3, ", small.Text);
                Assert.Equal((534, 267), (small.Picture.Width, small.Picture.Height));
                var poster = await View("pages.pdf", "2");
                Assert.Equal((1568, 784), (poster.Picture.Width, poster.Picture.Height));
                Assert.Contains("larger maxSize", poster.Text);
                var photo = await View("pages.pdf", "last");
                Assert.StartsWith("Page 3 of 3, ", photo.Text);
                Assert.InRange(photo.Picture.Width, 200, 1567);

                Assert.StartsWith("Slide 2 of 2, ", (await View("deck.pptx", "2")).Text);
                Assert.StartsWith("Page 2 of 2, ", (await View("letter.docx", "last")).Text);
                string note = (await View("note.rtf", "2")).Text;
                Assert.StartsWith("Page 2 of 2, ", note);
                // The damaged picture is gone before the page is drawn, so only the layout report knows about it.
                Assert.Contains("Not drawn exactly in this file: ", note);
                Assert.StartsWith("Page 1 of 1, ", (await View("text.odt", "1")).Text);
                Assert.StartsWith("Page 1 of 1, ", (await View("mail.eml", "1")).Text);
                var sheet = await View("book.xlsx", "Sales");
                Assert.StartsWith("Worksheet 2 of 2 (\"Sales\"), ", sheet.Text);
                Assert.Contains("smaller range", sheet.Text);
                Assert.DoesNotContain("unreadable", (await View("book.xlsx", "2", "A1:D20")).Text);

                foreach ((string path, string page, string? range) in new (string, string, string?)[] {
                    (Path.Combine(root, "outside.pdf"), "1", null), (File("pages.pdf"), "4", null), (File("pages.pdf"), "1-2", null),
                    (File("pages.pdf"), "1", "A1:B2"), (File("book.xlsx"), "1", "not a range")
                }) {
                    CallToolResult refused = await Call(path, page, range);
                    Assert.True(refused.IsError, path + " " + page + " " + range);
                    Assert.Empty(refused.Content.OfType<ImageContentBlock>());
                }
            }
            Assert.Equal(before, Directory.GetFileSystemEntries(root, "*", SearchOption.AllDirectories));
        } finally { Directory.Delete(root, recursive: true); }
    }

    [Fact]
    public async Task InspectAndFetchNameTheScannedPages() {
        using var temporary = new ReaderToolTemporaryDirectory();
        string path = Path.Combine(temporary.Path, "mixed.pdf"), many = Path.Combine(temporary.Path, "many.pdf");
        byte[] scan = NoisePng(16);
        Write(path, page => page is 2 or 4 or 5 or 6, 7);
        Write(many, page => page % 2 == 0, 400);
        var service = new OfficeImoAgentService(new AgentPathPolicy([temporary.Path]));

        AgentInspectResult inspected = await service.InspectAsync(path);
        AgentSearchResult search = await service.SearchAsync(path, "Native");
        AgentFetchResult fetched = await service.FetchAsync(search.SourceId, search.Results[0].Id);
        AgentInspectResult bounded = await service.InspectAsync(many, 1024);

        Assert.Equal("2,4-6", inspected.Extraction?.OcrPages);
        Assert.Equal("2,4-6", fetched.Extraction?.OcrPages);
        // A cut list stays a valid page selection, and a larger answer holds all of it.
        Assert.True(bounded.Extraction?.OcrPagesTruncated);
        Assert.True(OfficePageSelector.TryParse(bounded.Extraction!.OcrPages, out OfficePageSelector? listed));
        int[] cut = listed!.Resolve(400).ToArray();
        Assert.Equal(Enumerable.Range(1, cut.Length).Select(index => index * 2), cut);
        // Smaller answers shorten the list by whole entries, down to one entry.
        AgentInspectResult shorter = await service.InspectAsync(many, 700);
        Assert.True(shorter.Extraction!.OcrPagesTruncated);
        Assert.StartsWith(shorter.Extraction.OcrPages + ",", bounded.Extraction.OcrPages);
        AgentInspectResult smallest = await service.InspectAsync(many, 512);
        Assert.Equal("needs-ocr", smallest.Extraction?.Status);
        Assert.Equal("2", smallest.Extraction!.OcrPages);
        Assert.True(smallest.Extraction.OcrPagesTruncated);

        AgentInspectResult complete = await service.InspectAsync(many, 16000);
        Assert.False(complete.Extraction!.OcrPagesTruncated);
        Assert.Equal(string.Join(",", Enumerable.Range(1, 200).Select(index => index * 2)), complete.Extraction.OcrPages);

        void Write(string file, Func<int, bool> scanned, int count) => PdfDocument.Create(d => {
            for (int index = 1; index <= count; index++) {
                bool picture = scanned(index);
                d.Page(p => p.Size(OfficeLength.Points(200), OfficeLength.Points(200)).Margin(OfficeLength.Points(10)).Content(c => c.Item(i => {
                    if (picture) i.Image(scan, OfficeLength.Points(150), OfficeLength.Points(150)); else i.Paragraph(t => t.AddText("Native text"));
                })));
            }
        }).Save(file);
    }

    [Fact]
    public void AnInputReplacedAfterTheCheckIsNotOpenedOutsideTheAllowedFolder() {
        // Windows symbolic-link creation requires separate host privilege.
        if (OperatingSystem.IsWindows()) return;
        using var temporary = new ReaderToolTemporaryDirectory();
        string allowed = Directory.CreateDirectory(Path.Combine(temporary.Path, "allowed")).FullName;
        string folder = Directory.CreateDirectory(Path.Combine(allowed, "folder")).FullName;
        string outside = Directory.CreateDirectory(Path.Combine(temporary.Path, "outside")).FullName;
        foreach (string file in new[] { Path.Combine(allowed, "a.pdf"), Path.Combine(folder, "b.pdf") }) File.WriteAllText(file, "allowed");
        foreach (string name in new[] { "a.pdf", "b.pdf" }) File.WriteAllText(Path.Combine(outside, name), "outside");
        var policy = new AgentPathPolicy([allowed]);
        string replacedFile = policy.ResolveInput(Path.Combine(allowed, "a.pdf")), inReplacedFolder = policy.ResolveInput(Path.Combine(folder, "b.pdf"));
        using (var reader = new StreamReader(policy.OpenInput(inReplacedFolder))) Assert.Equal("allowed", reader.ReadToEnd());

        Assert.Throws<AgentUsageException>(() => policy.OpenInput(replacedFile, maxInputBytes: 6));

        File.Delete(replacedFile);
        File.CreateSymbolicLink(replacedFile, Path.Combine(outside, "a.pdf"));
        Directory.Delete(folder, recursive: true);
        Directory.CreateSymbolicLink(folder, outside);

        foreach (string path in new[] { replacedFile, inReplacedFolder }) {
            Assert.Throws<UnauthorizedAccessException>(() => policy.OpenInput(path));
            Assert.Throws<UnauthorizedAccessException>(() => OfficeImoToolPathSafety.OpenRegularFileForRead(path, followLinks: true,
                [OfficeImoToolPathSafety.ResolveExistingLinks(allowed)]));
        }
    }

    [Theory]
    [InlineData(ReaderInputKind.Pdf, "3")]
    [InlineData(ReaderInputKind.DjVu, null)]
    public void OnlyPdfFilesListPagesForTextRecognition(ReaderInputKind kind, string? pages) {
        var extraction = ReaderToolExtraction.FromDocument(new OfficeDocumentReadResult {
            Kind = kind, OcrCandidates = [new OfficeDocumentOcrCandidate { TextBlockCount = 0, Location = new ReaderLocation { PageNumber = 3 } }]
        });
        Assert.Equal("needs-ocr", extraction.Status);
        Assert.Equal(1, extraction.OcrCandidateCount);
        Assert.Equal(pages, extraction.OcrPages);
        Assert.False(extraction.OcrPagesTruncated);

        // An answer without room for one entry drops the list and still says that pages were left out.
        Assert.Equal(pages != null, extraction.RemoveOcrPages());
        Assert.Null(extraction.OcrPages);
        Assert.Equal(pages != null, extraction.OcrPagesTruncated);
    }

    private static string Text(CallToolResult result) => string.Join(" ", result.Content.OfType<TextContentBlock>().Select(item => item.Text));

    // Random colors do not compress, like a photograph or a scan.
    private static byte[] NoisePng(int size) {
        var random = new Random(7);
        var image = new OfficeRasterImage(size, size);
        for (int y = 0; y < size; y++)
            for (int x = 0; x < size; x++) image.SetPixel(x, y, OfficeColor.FromRgb((byte)random.Next(256), (byte)random.Next(256), (byte)random.Next(256)));
        return OfficeRasterImageEncoder.Encode(image, OfficeImageExportFormat.Png);
    }
}
