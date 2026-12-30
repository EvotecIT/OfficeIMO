using System.Text;
using System.Text.RegularExpressions;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Epub;
using OfficeIMO.Excel;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;
using OfficeIMO.Workflows;

namespace OfficeIMO.Workflows.Tests;

public sealed partial class OfficeWorkflowRunnerTests {
    [Fact]
    public void ImportedHtmlPrefersExplicitHtmlLanguageOverXmlLanguage() {
        EpubPublication publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "A book", Language = "en" });
        publication.AddChapter("body", "EPUB/body.xhtml", "Body",
            "<p lang='fr' xml:lang='de'>Bonjour.</p><p xml:lang='nl'>Hallo.</p>");
        EpubDocument book = EpubImportedPublication.Open(publication, CancellationToken.None);
        using var output = new MemoryStream();

        EpubImportedPublication.WriteHtml(book, output, new List<OfficeDiagnostic>(), CancellationToken.None);

        HtmlConversionDocument html = HtmlConversionDocument.Parse(Encoding.UTF8.GetString(output.ToArray()));
        var paragraphs = html.Document.QuerySelectorAll("p");
        Assert.Equal(new[] { "fr", "nl" }, paragraphs.Select(node => node.GetAttribute("lang")));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ImportedEbookKeepsAnEncodedLinkToTheChapterRoot(bool markdownAnchors) {
        EpubPublication publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "A book", Language = "en" });
        publication.AddChapter("body", "EPUB/body.xhtml", "Body", "<p><a href='#part%2520one'>Start</a></p>");
        XDocument chapter = publication.GetContentXml("body");
        chapter.Root!.SetAttributeValue("id", "part%20one");
        publication.SetContentXml("body", chapter);
        EpubDocument book = EpubImportedPublication.Open(publication, CancellationToken.None);
        using var output = new MemoryStream();

        EpubImportedPublication.WriteHtml(book, output, new List<OfficeDiagnostic>(), CancellationToken.None, markdownAnchors);

        HtmlConversionDocument html = HtmlConversionDocument.Parse(Encoding.UTF8.GetString(output.ToArray()));
        var link = Assert.Single(html.Document.QuerySelectorAll("p a"));
        Assert.Equal("#chapter-1-part%2520one", link.GetAttribute("href"));
        Assert.Single(html.Document.QuerySelectorAll("[id='chapter-1-part%20one']"));
    }

    [Theory]
    [InlineData(" -2 ", true)]
    [InlineData("   2       ", false)]
    public void ImportedMarkdownDiagnosesListStartsByValue(string start, bool expectedLoss) {
        EpubPublication publication = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "A book", Language = "en" });
        publication.AddChapter("body", "EPUB/body.xhtml", "Body", $"<ol start='{start}'><li>Item</li></ol>");
        EpubDocument book = EpubImportedPublication.Open(publication, CancellationToken.None);
        var diagnostics = new List<OfficeDiagnostic>();
        using var output = new MemoryStream();

        EpubImportedPublication.WriteHtml(book, output, diagnostics, CancellationToken.None, markdownAnchors: true);

        Assert.Equal(expectedLoss, diagnostics.Any(item => item.Code == "EBOOK_MARKDOWN_LIST_NUMBERING_OMITTED"));
    }

    [Fact]
    public void PdfLoadOptionsUseTheValidatedWorkflowByteBudget() {
        const long budget = 768L * 1024L * 1024L;

        PdfLoadOptions options = OfficeWorkflowRunner.CreatePdfLoadOptions("open", budget);

        Assert.Equal("open", options.Password);
        Assert.Equal(budget, options.Limits.MaxInputBytes);
    }

    [Fact]
    public async Task PdfConversionHonorsCallerReadLimits() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf");
        string output = Path.Combine(scope.Path, "converted.docx");
        var options = new PdfLoadOptions { Limits = new PdfReadLimits { MaxInputBytes = 32 } };

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "pdf-docx",
            InputPath = input,
            OutputPath = output,
            InputPdfLoadOptions = options
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Message.Contains("32", StringComparison.Ordinal));
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task PdfToHtmlPublishesOutputLargerThanHtmlIngestionNodeBudget() {
        using var scope = new TestDirectory();
        string input = System.IO.Path.Combine(scope.Path, "large.pdf"), output = System.IO.Path.Combine(scope.Path, "large.html");
        File.WriteAllBytes(input, PdfDocument.Create(compose => compose.Page(page => {
            page.Size(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(1600));
            page.Content(content => {
                for (int line = 0; line < 62_000; line++) content.Paragraph(paragraph => paragraph.AddText("line"));
            });
        })).ToBytes());

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert, InputPath = input, OutputPath = output, ConversionRouteId = "pdf-html"
        });

        Assert.True(result.Status == OfficeWorkflowStatus.Completed, result.Summary);
        var published = HtmlConversionDocument.Parse(File.ReadAllText(output), HtmlLoadOptions.CreateTrustedProfile()).Document;
        Assert.True(published.QuerySelectorAll("p").Count > 40_000);
    }

    [Fact]
    public void CatalogProjectsCanonicalRoutesAndSupportedExecutionContracts() {
        Assert.Equal(OfficeConversionCapabilityCatalog.All.Count, OfficeWorkflowCatalog.Routes.Count);
        Assert.Equal(
            [
                "accdb-mdb", "book-project-epub", "chm-epub", "chm-markdown", "chm-pdf", "csv-xlsx", "djvu-pdf", "doc-pdf", "docx-azw3", "docx-epub",
                "docx-odt", "docx-pdf",
                "ebook-cb7-cbz", "ebook-cb7-epub", "ebook-cb7-html", "ebook-cb7-markdown", "ebook-cb7-pdf",
                "ebook-cbr-cbz", "ebook-cbr-epub", "ebook-cbr-html", "ebook-cbr-markdown", "ebook-cbr-pdf",
                "ebook-cbt-cbz", "ebook-cbt-epub", "ebook-cbt-html", "ebook-cbt-markdown", "ebook-cbt-pdf",
                "ebook-cbz-epub", "ebook-cbz-html", "ebook-cbz-markdown", "ebook-cbz-pdf",
                "ebook-fb2-docx", "ebook-fb2-epub", "ebook-fb2-html", "ebook-fb2-markdown", "ebook-fb2-pdf",
                "ebook-mobi-epub", "ebook-mobi-html", "ebook-mobi-markdown", "ebook-mobi-pdf",
                "email-msg-eml", "email-pdf", "email-tnef-msg", "epub-azw3", "epub-docx", "epub-epub", "epub-html", "epub-pdf", "heic-pdf", "html-azw3", "html-docx", "html-epub", "html-pdf", "keynote-pdf", "keynote-pptx",
                "markdown-azw3", "markdown-docx", "markdown-epub", "markdown-pdf", "mdb-accdb", "notebook-docx", "notebook-html", "notebook-markdown", "notebook-pdf", "notebook-source-ipynb",
                "notebook-source-pdf", "numbers-pdf", "numbers-xlsx", "odg-pdf", "odp-pdf", "odp-pptx", "ods-pdf", "ods-xlsx", "odt-docx", "odt-epub", "odt-pdf", "pages-docx", "pages-pdf",
                "pdf-docx", "pdf-epub", "pdf-html", "pdf-pptx", "pdf-xlsx", "pptx-odp", "pptx-pdf", "project-docx", "project-html", "project-pdf", "project-pptx", "project-xlsx", "project-xml", "project-xml-mpp", "publisher-pdf", "rtf-docx",
                "rtf-epub", "rtf-pdf", "txt-epub", "txt-pdf", "visio-pdf", "web-articles-epub", "xlsx-csv", "xlsx-ods", "xlsx-pdf", "xps-pdf",
            ],
            OfficeWorkflowCatalog.ExecutableRoutes.Select(route => route.Id).OrderBy(id => id, StringComparer.Ordinal));
        Assert.All(OfficeWorkflowCatalog.Routes, route => Assert.True(route.Engine == "OfficeIMO" || route.Engine.StartsWith("OfficeIMO.", StringComparison.Ordinal)));
        Assert.All(OfficeWorkflowCatalog.Routes, route => {
            Assert.False(string.IsNullOrWhiteSpace(route.Api));
            Assert.False(string.IsNullOrWhiteSpace(route.ResultContract));
            Assert.False(string.IsNullOrWhiteSpace(route.SupportEvidence));
            Assert.False(string.IsNullOrWhiteSpace(route.TextFormattingContract));
        });
        Assert.All(OfficeWorkflowCatalog.ExecutableRoutes, route => Assert.True(route.CanExecute));
        Assert.Contains(OfficeWorkflowCatalog.Routes, route => !route.CanExecute);
    }

    [Theory]
    [InlineData(".ipynb", "notebook-source-ipynb")]
    [InlineData(".pdf", "notebook-source-pdf")]
    public async Task QuartoSourceUsesTheNotebookWorkflowAndReopensItsArtifact(string extension, string routeId) {
        using var scope = new TestDirectory();
        string input = System.IO.Path.Combine(scope.Path, "source.qmd");
        string output = System.IO.Path.Combine(scope.Path, "result" + extension);
        File.WriteAllText(input, """
            ---
            title: Reviewed observations
            ---

            ```{python}
            print("Visible source marker")
            ```
            """);

        OfficeWorkflowRoute? route = OfficeWorkflowCatalog.Find(".qmd", extension, executableOnly: true);
        Assert.NotNull(route);
        Assert.Equal(routeId, route.Id);
        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = route.Id,
            InputPath = input,
            OutputPath = output
        });

        Assert.True(result.Status == OfficeWorkflowStatus.Completed, result.Summary);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ConversionOutputReopened);
        if (extension == ".pdf") {
            using PdfDocument pdf = PdfDocument.Load(output);
            string text = pdf.ExtractText();
            Assert.Contains("Reviewed observations", text, StringComparison.Ordinal);
            Assert.Contains("Visible source marker", text, StringComparison.Ordinal);
        } else {
            using var notebook = Jupyter.JupyterDocument.Load(output);
            var code = Assert.Single(notebook.Cells, cell => cell.Kind == Jupyter.JupyterCellKind.Code);
            Assert.Contains("Visible source marker", code.Source, StringComparison.Ordinal);
            Assert.Equal("python", code.Language);
            Assert.Empty(code.Outputs);
        }
    }

    [Theory]
    [InlineData("source.md", "# Runner route marker", "markdown-docx")]
    [InlineData("source.office.md", "# Runner route marker", "markdown-docx")]
    [InlineData("source.rtf", @"{\rtf1\ansi Runner route marker\par}", "rtf-docx")]
    public async Task RunnerExecutesFrontDoorAndPairRoutesThroughTheSharedConverter(string name, string content, string routeId) {
        using var scope = new TestDirectory();
        string input = System.IO.Path.Combine(scope.Path, name), output = System.IO.Path.Combine(scope.Path, "result.docx");
        File.WriteAllText(input, content);

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert, ConversionRouteId = routeId, InputPath = input, OutputPath = output
        });

        Assert.True(result.Status == OfficeWorkflowStatus.Completed, result.Summary);
        Assert.NotNull(result.ConversionEvidence);
        using WordDocument document = WordDocument.Load(output);
        Assert.Contains(document.Paragraphs, paragraph => paragraph.Text.Contains("Runner route marker", StringComparison.Ordinal));
    }

    [Fact]
    public void PlainTextDefaultsToLiteralConversionAndMarkupRemainsExplicit() {
        Assert.Equal("txt-pdf", OfficeWorkflowCatalog.Find(".txt", ".pdf", executableOnly: false)?.Id);
        Assert.Equal("html-pdf", OfficeWorkflowCatalog.Find(".html", ".pdf", executableOnly: true)?.Id);
    }

    [Fact]
    public void CatalogAndRouteExtensionsCannotBeMutatedThroughRuntimeCollectionTypes() {
        Assert.IsNotType<OfficeWorkflowRoute[]>(OfficeWorkflowCatalog.Routes);
        IList<OfficeWorkflowRoute> routes = Assert.IsAssignableFrom<IList<OfficeWorkflowRoute>>(OfficeWorkflowCatalog.Routes);
        Assert.True(routes.IsReadOnly);
        Assert.Throws<NotSupportedException>(() => routes[0] = routes[1]);

        OfficeWorkflowRoute route = routes[0];
        Assert.IsNotType<string[]>(route.SourceExtensions);
        IList<string> extensions = Assert.IsAssignableFrom<IList<string>>(route.SourceExtensions);
        Assert.True(extensions.IsReadOnly);
        Assert.Throws<NotSupportedException>(() => extensions[0] = ".mutated");
        Assert.DoesNotContain(".mutated", OfficeWorkflowCatalog.Routes.SelectMany(static item => item.SourceExtensions));
    }

    [Theory]
    [InlineData("docx-pdf")]
    [InlineData("xlsx-pdf")]
    [InlineData("pptx-pdf")]
    [InlineData("html-pdf")]
    [InlineData("pdf-docx")]
    [InlineData("pdf-xlsx")]
    [InlineData("pdf-pptx")]
    [InlineData("pdf-html")]
    [InlineData("docx-epub")]
    [InlineData("markdown-epub")]
    [InlineData("html-epub")]
    public async Task EveryCatalogRoutePublishesAnArtifactThatWasReopened(string routeId) {
        using var scope = new TestDirectory();
        OfficeWorkflowRoute route = Assert.Single(OfficeWorkflowCatalog.Routes, item => item.Id == routeId);
        string input = CreateInput(scope.Path, routeId);
        string output = System.IO.Path.Combine(scope.Path, "result" + NormalizeExtension(route.TargetExtension));
        var runner = new OfficeWorkflowRunner();

        OfficeWorkflowResult result = await runner.RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            InputPath = input,
            OutputPath = output,
            ConversionRouteId = routeId,
            FileConflict = OfficeFileConflictPolicy.Fail
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(OfficeWorkflowFailureKind.None, result.FailureKind);
        Assert.Equal(output, result.OutputPath);
        Assert.True(File.Exists(output));
        Assert.True(result.OutputBytes > 0);
        OfficeDiagnostic reopened = Assert.Single(result.Diagnostics, diagnostic => diagnostic.Code == "conversion-output-reopened");
        Assert.Equal(result.OutputBytes.ToString(System.Globalization.CultureInfo.InvariantCulture), reopened.Details["stagedBytes"]);
        Assert.Equal(NormalizeExtension(route.TargetExtension), reopened.Details["format"]);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "AtomicPublication");
        if (reopened.Details["format"] == ".epub") {
            using var stream = File.OpenRead(output);
            EpubPublication publication = EpubPublication.Load(stream);
            Assert.Equal(routeId == "docx-epub" ? "Word book title" : "Opening chapter", publication.Title);
            Assert.Equal(2, publication.Spine.Count);
            var nav = publication.GetContentXml("navigation");
            XNamespace html = "http://www.w3.org/1999/xhtml";
            Assert.Equal(new[] { "Opening chapter", "Closing chapter" }, nav.Descendants(html + "a").Select(link => link.Value));
            foreach (string id in new[] { "chapter-1", "chapter-2" }) {
                var chapter = publication.GetContentXml(id);
                Assert.Contains(chapter.Descendants(html + "link"), link => (string?)link.Attribute("href") == "../styles/defaults.css");
            }
        }
    }

    [Fact]
    public void WordManuscriptRouteAdvertisesOnlyTheSupportedSourceExtension() {
        OfficeWorkflowRoute route = Assert.Single(OfficeWorkflowCatalog.ExecutableRoutes, item => item.Id == "docx-epub");
        Assert.Equal(new[] { ".docx" }, route.SourceExtensions);
        foreach (string extension in new[] { ".docm", ".dotx", ".dotm" }) {
            Assert.Null(OfficeWorkflowCatalog.Find(extension, ".epub", executableOnly: true));
            Assert.Equal("docx-pdf", OfficeWorkflowCatalog.Find(extension, ".pdf", executableOnly: true)?.Id);
        }
    }

    [Fact]
    public async Task FictionBookPdfValidationUsesTheRendererCredentials() {
        string source = Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.fb2.zip");
        using var directory = new TestDirectory();
        string output = Path.Combine(directory.Path, "encrypted.pdf");
        var html = new HtmlPdfExportOptions();
        html.PdfOptions.Encryption("reader", "owner");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "ebook-fb2-pdf",
            InputPath = source,
            OutputPath = output,
            ConversionOptions = new OfficeConversionOptions { HtmlPdf = html }
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(OfficePasswordFailureReason.Required, Assert.Throws<OfficePasswordException>(() => PdfDocument.Load(output)).Reason);
        var readOptions = new PdfLoadOptions { Password = "reader" };
        using PdfDocument reopened = PdfDocument.Load(output, readOptions);
        Assert.True(reopened.Inspect(readOptions).PageCount > 0);
    }

    [Theory]
    [InlineData("docx")]
    [InlineData("md")]
    [InlineData("html")]
    public async Task FictionBookExportsNestedSectionsAndNotes(string extension) {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "ridge.fb2");
        string output = Path.Combine(scope.Path, "ridge." + extension);
        await File.WriteAllTextAsync(input, """
            <FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
              <stylesheet type="text/css">.marker { font-weight: bold; font-style: italic; }</stylesheet>
              <description><title-info><book-title>North ridge</book-title><lang>en</lang></title-info></description>
              <body><section><title><p>Approach</p></title><section><title><p>Pass</p></title>
                <p><style name="marker">Snow line</style> <a type="note" l:href="#n">1</a><image l:href="#marker" alt="Trail marker"/></p>
              </section></section></body>
              <body name="notes"><section id="n"><p>Measured in May</p></section></body>
              <binary id="marker" content-type="image/png">iVBORw0KGgoAAAANSUhEUgAAAAQAAAAECAIAAAAmkwkpAAAAEUlEQVR4nGP4/64BjhiI4wAA+XEm0Utcx+UAAAAASUVORK5CYII=</binary>
            </FictionBook>
            """);
        await OfficeConverter.ConvertAsync(input, output, new OfficeConversionOptions());
        string text;
        if (extension == "docx") {
            using WordDocument document = WordDocument.Load(output);
            Assert.Equal("North ridge", document.Properties.Title);
            Assert.Contains(document.Paragraphs.SelectMany(paragraph => paragraph.GetRuns()),
                run => run.Text.Contains("Snow line") && run.Bold && run.Italic);
            Assert.Single(document.Images);
            text = string.Join(" ", document.Paragraphs.Select(paragraph => paragraph.Text));
        } else {
            text = await File.ReadAllTextAsync(output);
            Assert.Contains("data:image/png;base64,iVBOR", text);
        }
        Assert.Contains("Pass", text);
        Assert.Contains("Snow line", text);
        if (extension == "html") Assert.Contains("<strong><em>Snow line</em></strong>", text);
        if (extension == "md") Assert.Contains("**_Snow line_**", text);
        Assert.Contains("Measured in May", text);
    }

    [Fact]
    public async Task FictionBookBeyondTheDefaultHtmlNodeLimitRetainsTheLinkedFinalSectionInWord() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "long.fb2");
        string output = Path.Combine(scope.Path, "long.docx");
        // Cross the HTML node limit with a bounded number of Word paragraphs.
        string paragraph = "<p>" + string.Concat(Enumerable.Repeat("<strong>x</strong>", 10)) + "</p>";
        await File.WriteAllTextAsync(input, """
            <FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
              <body><section><p><a l:href="#end">Last section</a></p>
            """ + string.Concat(Enumerable.Repeat(paragraph, 5_000)) + """
              </section><section id="end"><p>End of the trail</p></section></body>
            </FictionBook>
            """);

        await OfficeConverter.ConvertAsync(input, output, new OfficeConversionOptions());

        using var archive = ZipFile.OpenRead(output);
        using Stream body = archive.GetEntry("word/document.xml")!.Open();
        XElement document = XElement.Load(body);
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        Assert.Contains(document.Descendants(w + "t"), text => text.Value == "End of the trail");
        var link = document.Descendants(w + "hyperlink").First(item => item.Value == "Last section");
        string? anchor = (string?)link.Attribute(w + "anchor");
        Assert.False(string.IsNullOrEmpty(anchor));
        Assert.Contains(document.Descendants(w + "bookmarkStart"), item => (string?)item.Attribute(w + "name") == anchor);
    }

    [Fact]
    public async Task FictionBookMarkdownRetainsLinksIntoCodeAndReportsTheMovedTarget() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "code.fb2");
        string output = Path.Combine(scope.Path, "code.md");
        await File.WriteAllTextAsync(input, """
            <FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
              <body>
                <p><a l:href="#example">Code target</a></p>
                <p><code><style id="example" name="inline">inline code</style></code></p>
              </body>
            </FictionBook>
            """);

        OfficeConversionReport report = await OfficeConverter.ConvertAsync(input, output, new OfficeConversionOptions {
            RouteId = "ebook-fb2-markdown"
        });

        string markdown = await File.ReadAllTextAsync(output);
        Match link = Regex.Match(markdown, """<a href="#([^"]+)">Code target</a>""");
        Assert.True(link.Success);
        Assert.Contains($"""<a id="{link.Groups[1].Value}"></a>""", markdown);
        Assert.Contains("`inline code`", markdown);
        Assert.Contains(report.Diagnostics, item => item.Code == "EBOOK_MARKDOWN_ANCHOR_RELOCATED" &&
            item.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public async Task ImportedMarkdownAppliesOutputLimitToThePublishedArtifact() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "book.fb2");
        string output = Path.Combine(scope.Path, "book.md");
        await File.WriteAllTextAsync(input, """
            <FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0"><body>
            """ + string.Concat(Enumerable.Repeat("<p>word</p>", 1_000)) + "</body></FictionBook>");
        var options = new OfficeConversionOptions {
            RouteId = "ebook-fb2-markdown", MaxOutputBytes = 8 * 1024,
            FileConflict = OfficeFileConflictPolicy.Replace
        };

        await OfficeConverter.ConvertAsync(input, output, options);

        string markdown = await File.ReadAllTextAsync(output);
        Assert.Equal(1_000, Regex.Matches(markdown, "word").Count);
        options.MaxOutputBytes = 64;
        Assert.Equal("MaxOutputBytes", (await Assert.ThrowsAsync<OfficeLimitExceededException>(() => OfficeConverter.ConvertAsync(input, output, options))).LimitName);
        Assert.Equal(markdown, await File.ReadAllTextAsync(output));
    }

    [Theory]
    [InlineData("epub")]
    [InlineData("docx")]
    public async Task ConvertsProviderBookUsingItsCompoundFilename(string format) {
        using var scope = new TestDirectory();
        string output = Path.Combine(scope.Path, "book." + format);
        string fixture = Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.fb2.zip");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "ebook-fb2-" + format,
            InputPath = "content://provider/book",
            InputStream = new OfficeWorkflowStreamInput("book.fb2.zip",
                _ => Task.FromResult<Stream>(File.OpenRead(fixture))),
            OutputPath = output
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Contains(result.Diagnostics, finding => finding.Code == "conversion-output-reopened");
        if (format == "docx") {
            using WordDocument document = WordDocument.Load(output);
            Assert.Contains(document.Paragraphs, paragraph => paragraph.Text.Contains("Opening Signal"));
            return;
        }
        using var artifact = File.OpenRead(output);
        Assert.Equal("Harbour Signal", EpubPublication.Load(artifact).Title);
    }

    [Fact]
    public async Task ManuscriptProviderStreamUsesTheSelectedFilenameForItsTitle() {
        using var scope = new TestDirectory();
        byte[] source = Encoding.UTF8.GetBytes("A manuscript paragraph without a heading.");
        string output = Path.Combine(scope.Path, "result.epub");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "markdown-epub",
            InputPath = "content://provider/selected",
            InputStream = new OfficeWorkflowStreamInput("My Novel.md",
                _ => Task.FromResult<Stream>(new MemoryStream(source, writable: false))),
            OutputPath = output
        });

        Assert.True(result.Succeeded, result.Summary);
        using FileStream stream = File.OpenRead(output);
        Assert.Equal("My Novel", EpubPublication.Load(stream).Title);
    }

    [Theory]
    [InlineData("docx-pdf")]
    [InlineData("xlsx-pdf")]
    [InlineData("pptx-pdf")]
    public async Task OpenXmlConversionRejectsHighlyCompressedPackagePart(string routeId) {
        using var scope = new TestDirectory();
        string input = CreateInput(scope.Path, routeId);
        using (ZipArchive archive = ZipFile.Open(input, ZipArchiveMode.Update)) {
            using Stream part = archive.CreateEntry("oversized-data.bin", CompressionLevel.Optimal).Open();
            part.Write(new byte[8 * 1024 * 1024]);
        }
        string output = Path.Combine(scope.Path, "result.pdf");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            InputPath = input,
            OutputPath = output,
            ConversionRouteId = routeId
        });

        Assert.False(result.Succeeded);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task HtmlToPdfLoadsRelativeImagesFromTheHtmlDirectory() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.html");
        string image = Path.Combine(scope.Path, "pixel.png");
        string output = Path.Combine(scope.Path, "result.pdf");
        File.WriteAllBytes(image, Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="));
        File.WriteAllText(input, "<!doctype html><html><body><img src=\"pixel.png\" alt=\"pixel\"></body></html>", Encoding.UTF8);

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "html-pdf",
            InputPath = input,
            OutputPath = output
        });

        Assert.True(result.Succeeded, result.Summary);
        IReadOnlyList<PdfExtractedImage> images = PdfDocument.Load(File.ReadAllBytes(output)).Images.Extract();
        Assert.True(images.Count > 0, string.Join(Environment.NewLine, result.Diagnostics.Select(diagnostic => diagnostic.Code + ": " + diagnostic.Message)));
    }

    [Fact]
    public async Task HtmlToPdfDoesNotLoadRelativeImagesOutsideTheHtmlDirectory() {
        using var scope = new TestDirectory();
        string sourceDirectory = Path.Combine(scope.Path, "source");
        Directory.CreateDirectory(sourceDirectory);
        string input = Path.Combine(sourceDirectory, "source.html");
        string image = Path.Combine(scope.Path, "outside.png");
        string output = Path.Combine(scope.Path, "result.pdf");
        File.WriteAllBytes(image, Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="));
        File.WriteAllText(input, "<!doctype html><html><body><img src=\"../outside.png\" alt=\"outside\"></body></html>", Encoding.UTF8);

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "html-pdf",
            InputPath = input,
            OutputPath = output
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Empty(PdfDocument.Load(File.ReadAllBytes(output)).Images.Extract());
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == "HtmlRenderResourceUnavailable");
    }

    [Fact]
    public async Task HtmlToPdfAppliesTheWorkflowInputBudgetToRelativeResources() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.html");
        string image = Path.Combine(scope.Path, "pixel.png");
        string output = Path.Combine(scope.Path, "result.pdf");
        byte[] imageBytes = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        byte[] htmlBytes = Encoding.UTF8.GetBytes("<!doctype html><html><body><img src=\"pixel.png\" alt=\"pixel\"></body></html>");
        File.WriteAllBytes(image, imageBytes);
        File.WriteAllBytes(input, htmlBytes);

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "html-pdf",
            InputPath = input,
            OutputPath = output,
            Limits = new OfficeOperationLimits {
                MaxInputBytes = htmlBytes.LongLength + imageBytes.LongLength - 1L
            }
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Empty(PdfDocument.Load(File.ReadAllBytes(output)).Images.Extract());
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code is "HtmlRenderResourceUnavailable" or "HtmlRenderResourceByteLimitExceeded" or "HtmlRenderResourceLoadFailed");
    }

    [Fact]
    public async Task ConversionStopsWhileSerializingAtTheConfiguredOutputLimit() {
        using var scope = new TestDirectory();
        string input = CreateInput(scope.Path, "docx-pdf");
        string output = System.IO.Path.Combine(scope.Path, "bounded.pdf");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "docx-pdf",
            InputPath = input,
            OutputPath = output,
            FileConflict = OfficeFileConflictPolicy.Fail,
            Limits = new OfficeOperationLimits {
                MaxInputBytes = 16L * 1024L * 1024L,
                MaxOutputBytes = 128L
            }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.OutputFailed, result.FailureKind);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Message.Contains("output limit", StringComparison.Ordinal));
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task ManuscriptZipLimitPreservesTheExistingDestination() {
        using var scope = new TestDirectory();
        string input = CreateInput(scope.Path, "html-epub");
        string output = Path.Combine(scope.Path, "existing.epub");
        byte[] original = [6, 2, 0, 7];
        await File.WriteAllBytesAsync(output, original);

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "html-epub",
            InputPath = input,
            OutputPath = output,
            FileConflict = OfficeFileConflictPolicy.Replace,
            Limits = new OfficeOperationLimits { MaxOutputBytes = 128L }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.OutputFailed, result.FailureKind);
        Assert.Equal(original, await File.ReadAllBytesAsync(output));
        Assert.Empty(Directory.GetFiles(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task ManuscriptPublicationReopensWithTheRequestedMetadataBudget() {
        using var scope = new TestDirectory();
        string input = CreateInput(scope.Path, "html-epub");
        string output = Path.Combine(scope.Path, "expanded-metadata.epub");
        long defaultMetadataBytes = new EpubPublicationLoadOptions().MaxMetadataBytes;
        var options = new EpubManuscriptOptions {
            Title = new string('a', checked((int)defaultMetadataBytes)),
            RetentionLimits = new EpubPublicationLoadOptions { MaxMetadataBytes = defaultMetadataBytes + 32_768 }
        };

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "html-epub",
            InputPath = input,
            OutputPath = output,
            ConversionOptions = new OfficeConversionOptions {
                RouteOptions = new OfficeWorkflowRouteOptions { EpubManuscript = options }
            }
        });

        Assert.True(result.Succeeded, result.Summary);
        using ZipArchive epub = ZipFile.OpenRead(output);
        Assert.True(epub.GetEntry("EPUB/package.opf")!.Length > defaultMetadataBytes);
    }

    [Fact]
    public async Task OptimizationStopsWhileSerializingAtTheConfiguredOutputLimit() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", new string('x', 4096));
        string output = Path.Combine(scope.Path, "bounded-optimized.pdf");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Optimize,
            InputPath = input,
            OutputPath = output,
            Limits = new OfficeOperationLimits {
                MaxInputBytes = 16L * 1024L * 1024L,
                MaxOutputBytes = 128L
            }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.OutputFailed, result.FailureKind);
        Assert.Contains("while it was being serialized", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task PdfToHtmlStopsWhileRenderingAtTheConfiguredOutputLimit() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", new string('x', 512));
        string output = Path.Combine(scope.Path, "bounded.html");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "pdf-html",
            InputPath = input,
            OutputPath = output,
            Limits = new OfficeOperationLimits {
                MaxInputBytes = 16L * 1024L * 1024L,
                MaxOutputBytes = 256L
            }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.OutputFailed, result.FailureKind);
        Assert.Contains("being rendered", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task ComparisonAppliesConfiguredOutputLimitWhileRetainingRenderArtifacts() {
        using var scope = new TestDirectory();
        string left = CreatePdf(scope.Path, "left.pdf", "Expected");
        string right = CreatePdf(scope.Path, "right.pdf", "Actual");
        string output = Path.Combine(scope.Path, "bounded-comparison.html");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Compare,
            InputPath = left,
            ComparisonPath = right,
            OutputPath = output,
            Limits = new OfficeOperationLimits {
                MaxInputBytes = 16L * 1024L * 1024L,
                MaxOutputBytes = 256L
            }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.OperationFailed, result.FailureKind);
        Assert.Contains(nameof(OfficeOperationLimits.MaxOutputBytes), result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task HtmlToPdfRejectsOutputProfilesItCannotHonor() {
        using var scope = new TestDirectory();
        string input = CreateInput(scope.Path, "html-pdf");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "html-pdf",
            InputPath = input,
            OutputPath = System.IO.Path.Combine(scope.Path, "lightweight.pdf"),
            OutputProfile = OfficeConversionProfile.Lightweight
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.ValidationFailed, result.FailureKind);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Message.Contains("supports only the Faithful output profile", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("pdf-docx")]
    [InlineData("pdf-xlsx")]
    [InlineData("pdf-pptx")]
    [InlineData("pdf-html")]
    public async Task PdfImportRoutesRejectOutputProfilesTheyCannotHonor(string routeId) {
        using var scope = new TestDirectory();
        OfficeWorkflowRoute route = Assert.Single(OfficeWorkflowCatalog.Routes, item => item.Id == routeId);
        string input = CreateInput(scope.Path, routeId);
        string output = System.IO.Path.Combine(scope.Path, "unsupported" + NormalizeExtension(route.TargetExtension));

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = routeId,
            InputPath = input,
            OutputPath = output,
            OutputProfile = OfficeConversionProfile.Lightweight
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains("supports only the Faithful output profile", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task OptimizeRejectsTextOnlyProfileInsteadOfSubstitutingLosslessWebProfile() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf");
        string output = Path.Combine(scope.Path, "text-only.pdf");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Optimize,
            InputPath = input,
            OutputPath = output,
            OutputProfile = OfficeConversionProfile.TextOnly
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Contains("does not support the TextOnly output profile", result.Summary, StringComparison.Ordinal);
        Assert.False(File.Exists(output));
    }

    [Fact]
    public void InputReaderEnforcesTheLimitAgainstBytesReadFromTheOpenedHandle() {
        using var source = new UnderreportedLengthStream(new byte[17], reportedLength: 16);

        OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
            OfficeWorkflowInputReader.ReadAllBytes(source, "growing.pdf", 16, CancellationToken.None));

        Assert.Contains("above the configured 16-byte limit", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlInputPreservesTheSourceFileAsItsBaseUri() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.html");
        byte[] html = Encoding.UTF8.GetBytes("<!doctype html><html><body><img src='assets/chart.png'></body></html>");

        HtmlConversionDocument document = OfficeWorkflowRunner.ParseHtmlInput(html, input);

        Assert.Equal(new Uri(Path.GetFullPath(input)), document.BaseUri);
    }

    [Fact]
    public void HtmlInputUsesItsDeclaredSourceEncoding() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.html");
        byte[] prefix = Encoding.ASCII.GetBytes("<!doctype html><meta charset='windows-1252'><p>caf");
        byte[] suffix = Encoding.ASCII.GetBytes("</p>");
        byte[] html = prefix.Concat(new byte[] { 0xE9 }).Concat(suffix).ToArray();

        HtmlConversionDocument document = OfficeWorkflowRunner.ParseHtmlInput(html, input);

        Assert.Contains("café", document.SourceHtml, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlInputParsingHonorsCancellation() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.html");
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.ThrowsAny<OperationCanceledException>(() => OfficeWorkflowRunner.ParseHtmlInput(
            Encoding.UTF8.GetBytes("<!doctype html><p>cancelled</p>"),
            input,
            cancellation.Token));
    }

    [Fact]
    public async Task CancellationDuringActiveHtmlConversionStopsBeforePublication() {
        using var scope = new TestDirectory();
        string input = Path.Combine(scope.Path, "source.html");
        string output = Path.Combine(scope.Path, "cancelled.pdf");
        var html = new StringBuilder("<!doctype html><html><body>");
        for (int index = 0; index < 40_000; index++) {
            html.Append("<p>Cancellation checkpoint ").Append(index).Append(" with enough text to exercise layout.</p>");
        }
        html.Append("</body></html>");
        await File.WriteAllTextAsync(input, html.ToString());
        using var cancellation = new CancellationTokenSource();
        var executionReported = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var progress = new InlineProgress<OfficeWorkflowProgress>(update => {
            if (update.Stage == "execute") executionReported.TrySetResult();
        });

        Task<OfficeWorkflowResult> run = new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            InputPath = input,
            OutputPath = output,
            ConversionRouteId = "html-pdf"
        }, progress, cancellation.Token);
        await executionReported.Task.WaitAsync(TimeSpan.FromSeconds(5));
        await Task.Delay(25);
        Assert.False(run.IsCompleted);
        cancellation.Cancel();

        OfficeWorkflowResult result = await run;

        Assert.True(result.Status == OfficeWorkflowStatus.Canceled, result.Summary);
        Assert.False(File.Exists(output));
        Assert.Empty(Directory.GetFiles(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task BatchProgressUsesStableIndicesAndReturnsBeforeTheFinalCallback() {
        using var scope = new TestDirectory();
        string first = CreatePdf(scope.Path, "first.pdf");
        string second = CreatePdf(scope.Path, "second.pdf");
        var updates = new List<OfficeWorkflowProgress>();

        IReadOnlyList<OfficeWorkflowResult> results = await new OfficeWorkflowRunner().RunBatchAsync([
            new OfficeWorkflowRequest { Id = "first", Operation = OfficeWorkflowOperation.Inspect, InputPath = first },
            new OfficeWorkflowRequest { Id = "second", Operation = OfficeWorkflowOperation.Inspect, InputPath = second }
        ], new InlineProgress<OfficeWorkflowProgress>(updates.Add));

        Assert.Equal(2, results.Count);
        Assert.NotEmpty(updates);
        Assert.All(updates.Where(update => update.RequestId == "first"), update => Assert.StartsWith("1 of 2", update.Message, StringComparison.Ordinal));
        Assert.All(updates.Where(update => update.RequestId == "second"), update => Assert.StartsWith("2 of 2", update.Message, StringComparison.Ordinal));
        Assert.Equal(1D, updates[^1].OverallFraction);
        Assert.True(updates.Select(update => update.OverallFraction).SequenceEqual(updates.Select(update => update.OverallFraction).OrderBy(value => value)));
    }

    [Fact]
    public async Task BatchSnapshotsEveryRequestBeforeExecutingTheFirstItem() {
        using var scope = new TestDirectory();
        string first = CreatePdf(scope.Path, "first.pdf");
        string second = CreatePdf(scope.Path, "second.pdf");
        var laterRequest = new OfficeWorkflowRequest {
            Id = "second",
            Operation = OfficeWorkflowOperation.Inspect,
            InputPath = second,
            Limits = new OfficeOperationLimits()
        };
        bool mutated = false;
        var progress = new InlineProgress<OfficeWorkflowProgress>(update => {
            if (mutated || update.RequestId != "first" || update.Stage != "execute") return;
            mutated = true;
            laterRequest.Id = "mutated";
            laterRequest.Operation = OfficeWorkflowOperation.Convert;
            laterRequest.InputPath = Path.Combine(scope.Path, "missing.pdf");
            laterRequest.ConversionRouteId = "missing-route";
            laterRequest.Limits.MaxInputBytes = 1L;
        });

        IReadOnlyList<OfficeWorkflowResult> results = await new OfficeWorkflowRunner().RunBatchAsync([
            new OfficeWorkflowRequest { Id = "first", Operation = OfficeWorkflowOperation.Inspect, InputPath = first },
            laterRequest
        ], progress);

        Assert.True(mutated);
        Assert.Equal(2, results.Count);
        Assert.Equal("second", results[1].RequestId);
        Assert.Equal(OfficeWorkflowOperation.Inspect, results[1].Operation);
        Assert.Equal(OfficeWorkflowStatus.Completed, results[1].Status);
    }

    [Fact]
    public async Task PreCancelledBatchDoesNotEnumerateItsSource() {
        bool enumerated = false;
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        IReadOnlyList<OfficeWorkflowResult> results = await new OfficeWorkflowRunner().RunBatchAsync(
            EnumerateRequests(),
            cancellationToken: cancellation.Token);

        Assert.Empty(results);
        Assert.False(enumerated);

        IEnumerable<OfficeWorkflowRequest> EnumerateRequests() {
            enumerated = true;
            yield return new OfficeWorkflowRequest { InputPath = "unused.pdf" };
        }
    }

    [Fact]
    public async Task BatchEnumerationStopsOnCancellationBeforeExecutingPartialInput() {
        using var cancellation = new CancellationTokenSource();
        int enumerated = 0;

        IReadOnlyList<OfficeWorkflowResult> results = await new OfficeWorkflowRunner().RunBatchAsync(
            EnumerateRequests(),
            cancellationToken: cancellation.Token);

        Assert.Empty(results);
        Assert.Equal(2, enumerated);

        IEnumerable<OfficeWorkflowRequest> EnumerateRequests() {
            enumerated++;
            yield return new OfficeWorkflowRequest { InputPath = "unused.pdf" };
            cancellation.Cancel();
            enumerated++;
            yield return new OfficeWorkflowRequest { InputPath = "unused.pdf" };
        }
    }

    [Fact]
    public async Task BatchRejectsMoreThanTheBoundedRequestCountBeforeExecution() {
        OfficeWorkflowRequest[] requests = Enumerable.Range(0, OfficeWorkflowRunner.MaxBatchRequestCount + 1)
            .Select(static _ => new OfficeWorkflowRequest { InputPath = "unused.pdf" })
            .ToArray();

        InvalidOperationException exception = await Assert.ThrowsAsync<InvalidOperationException>(() =>
            new OfficeWorkflowRunner().RunBatchAsync(requests));

        Assert.Contains(OfficeWorkflowRunner.MaxBatchRequestCount.ToString("N0"), exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task PreCancelledRequestPublishesNothingAndLeavesNoStagingFile() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf");
        string output = System.IO.Path.Combine(scope.Path, "cancelled.pdf");
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Optimize,
            InputPath = input,
            OutputPath = output
        }, cancellationToken: cancellation.Token);

        Assert.Equal(OfficeWorkflowStatus.Canceled, result.Status);
        Assert.Equal(OfficeWorkflowFailureKind.None, result.FailureKind);
        Assert.False(File.Exists(output));
        Assert.Empty(Directory.GetFiles(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task CancellationFromOutputValidationProgressPublishesNothingAndRemovesTheStagingFile() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf");
        string output = Path.Combine(scope.Path, "cancelled.pdf");
        using var cancellation = new CancellationTokenSource();
        var progress = new InlineProgress<OfficeWorkflowProgress>(update => {
            if (update.Stage == "validate-output") cancellation.Cancel();
        });

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Optimize,
            InputPath = input,
            OutputPath = output
        }, progress, cancellation.Token);

        Assert.Equal(OfficeWorkflowStatus.Canceled, result.Status);
        Assert.False(File.Exists(output));
        Assert.Empty(Directory.GetFiles(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task CancellationFromPublishProgressPreservesTheExistingArtifact() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf");
        string output = Path.Combine(scope.Path, "existing.pdf");
        await File.WriteAllTextAsync(output, "existing artifact");
        using var cancellation = new CancellationTokenSource();
        var progress = new InlineProgress<OfficeWorkflowProgress>(update => {
            if (update.Stage == "publish") cancellation.Cancel();
        });

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Optimize,
            InputPath = input,
            OutputPath = output,
            FileConflict = OfficeFileConflictPolicy.Replace
        }, progress, cancellation.Token);

        Assert.Equal(OfficeWorkflowStatus.Canceled, result.Status);
        Assert.Equal("existing artifact", await File.ReadAllTextAsync(output));
        Assert.Empty(Directory.GetFiles(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task CancellationReturnsTheValidatedIdentityWhenTheMutableRequestChanges() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf");
        using var cancellation = new CancellationTokenSource();
        var request = new OfficeWorkflowRequest {
            Id = "original-request",
            Operation = OfficeWorkflowOperation.Inspect,
            InputPath = input
        };
        var progress = new InlineProgress<OfficeWorkflowProgress>(update => {
            if (update.Stage != "validate") return;
            request.Id = "mutated-request";
            request.Operation = OfficeWorkflowOperation.Repair;
            cancellation.Cancel();
        });

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(request, progress, cancellation.Token);

        Assert.Equal(OfficeWorkflowStatus.Canceled, result.Status);
        Assert.Equal("original-request", result.RequestId);
        Assert.Equal(OfficeWorkflowOperation.Inspect, result.Operation);
    }

    [Fact]
    public async Task ThrowingFinalProgressObserverDoesNotTurnPublishedSuccessIntoFailure() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf");
        string output = Path.Combine(scope.Path, "optimized.pdf");
        var progress = new InlineProgress<OfficeWorkflowProgress>(update => {
            if (update.Stage == "complete") throw new InvalidOperationException("Observer failed after publication.");
        });

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Id = "published-request",
            Operation = OfficeWorkflowOperation.Optimize,
            InputPath = input,
            OutputPath = output,
            FileConflict = OfficeFileConflictPolicy.Fail
        }, progress);

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal("published-request", result.RequestId);
        Assert.Equal(output, result.OutputPath);
        Assert.True(File.Exists(output));
    }

    [Fact]
    public async Task CollisionPoliciesFailRenameAndReplaceWithoutPartialArtifacts() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf");
        string output = System.IO.Path.Combine(scope.Path, "optimized.pdf");
        await File.WriteAllTextAsync(output, "existing");
        var runner = new OfficeWorkflowRunner();

        OfficeWorkflowResult failed = await runner.RunAsync(Optimize(input, output, OfficeFileConflictPolicy.Fail));
        Assert.Equal(OfficeWorkflowStatus.Failed, failed.Status);
        Assert.Equal(OfficeWorkflowFailureKind.OutputFailed, failed.FailureKind);
        Assert.Equal("existing", await File.ReadAllTextAsync(output));

        OfficeWorkflowResult renamed = await runner.RunAsync(Optimize(input, output, OfficeFileConflictPolicy.Rename));
        Assert.True(renamed.Succeeded, renamed.Summary);
        Assert.Equal(System.IO.Path.Combine(scope.Path, "optimized (1).pdf"), renamed.OutputPath);
        Assert.Equal("existing", await File.ReadAllTextAsync(output));

        OfficeWorkflowResult replaced = await runner.RunAsync(Optimize(input, output, OfficeFileConflictPolicy.Replace));
        Assert.True(replaced.Succeeded, replaced.Summary);
        Assert.NotEqual("existing", await File.ReadAllTextAsync(output));
        Assert.Empty(Directory.GetFiles(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task GeneralWorkflowResultClassifiesMissingInput() {
        using var scope = new TestDirectory();
        string missing = Path.Combine(scope.Path, "missing.pdf");
        OfficeWorkflowResult missingResult = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Inspect,
            InputPath = missing
        });

        Assert.Equal(OfficeWorkflowFailureKind.InputNotFound, missingResult.FailureKind);
    }

    [Fact]
    public async Task GeneralWorkflowValidationRejectsUndefinedEnumValues() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf");
        OfficeWorkflowRequest[] requests = [
            new OfficeWorkflowRequest {
                Operation = (OfficeWorkflowOperation)999,
                InputPath = input
            },
            new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Inspect,
                InputPath = input,
                FileConflict = (OfficeFileConflictPolicy)999
            },
            new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Inspect,
                InputPath = input,
                OutputProfile = (OfficeConversionProfile)999
            }
        ];

        foreach (OfficeWorkflowRequest request in requests) {
            OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(request);
            OfficeDiagnostic failure = Assert.Single(result.Diagnostics, diagnostic => diagnostic.Code == "WorkflowFailed");

            Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
            Assert.Equal(OfficeWorkflowFailureKind.ValidationFailed, result.FailureKind);
            Assert.Equal("validate", failure.Details["stage"]);
        }
    }

    [Fact]
    public async Task GeneralWorkflowFailureDiagnosticReportsTheActiveOutputStage() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf");
        string output = Path.Combine(scope.Path, "occupied.pdf");
        await File.WriteAllTextAsync(output, "existing");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Optimize,
            InputPath = input,
            OutputPath = output,
            FileConflict = OfficeFileConflictPolicy.Fail
        });
        OfficeDiagnostic failure = Assert.Single(result.Diagnostics, diagnostic => diagnostic.Code == "WorkflowFailed");

        Assert.Equal(OfficeWorkflowFailureKind.OutputFailed, result.FailureKind);
        Assert.Equal("output", failure.Details["stage"]);
    }

    [Fact]
    public async Task RenamePolicySkipsARequestedPathOccupiedByADirectory() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf");
        string output = System.IO.Path.Combine(scope.Path, "optimized.pdf");
        Directory.CreateDirectory(output);

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(
            Optimize(input, output, OfficeFileConflictPolicy.Rename));

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(System.IO.Path.Combine(scope.Path, "optimized (1).pdf"), result.OutputPath);
        Assert.True(Directory.Exists(output));
        Assert.True(File.Exists(result.OutputPath));
    }

    [Fact]
    public async Task MalformedPdfInspectionReturnsExplicitReadAndRepairEvidence() {
        using var scope = new TestDirectory();
        string validPath = CreatePdf(scope.Path, "valid.pdf");
        string malformedPath = System.IO.Path.Combine(scope.Path, "malformed.pdf");
        string raw = Encoding.Latin1.GetString(await File.ReadAllBytesAsync(validPath));
        string malformed = Regex.Replace(raw, "startxref\\r?\\n\\d+", "startxref\n0", RegexOptions.CultureInvariant);
        await File.WriteAllBytesAsync(malformedPath, Encoding.Latin1.GetBytes(malformed));

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Inspect,
            InputPath = malformedPath
        });

        Assert.True(result.Succeeded, result.Summary);
        PdfHealthSnapshot before = Assert.IsType<PdfHealthSnapshot>(result.HealthReport?.Before);
        Assert.True(before.CanRead);
        Assert.True(before.RepairCount > 0 || before.Diagnostics.Count > 0);
    }

    [Fact]
    public async Task MalformedRepairPlanUsesCanonicalPlannerAndMatchesExecution() {
        using var scope = new TestDirectory();
        string validPath = CreatePdf(scope.Path, "valid.pdf");
        string malformedPath = Path.Combine(scope.Path, "malformed.pdf");
        string raw = Encoding.Latin1.GetString(await File.ReadAllBytesAsync(validPath));
        string malformed = Regex.Replace(raw, "startxref\\r?\\n\\d+", "startxref\n0", RegexOptions.CultureInvariant);
        await File.WriteAllBytesAsync(malformedPath, Encoding.Latin1.GetBytes(malformed));
        string repairedPath = Path.Combine(scope.Path, "repaired.pdf");
        var runner = new OfficeWorkflowRunner();

        OfficeWorkflowResult plan = await runner.RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.RepairPlan,
            InputPath = malformedPath
        });
        OfficeWorkflowResult repair = await runner.RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Repair,
            InputPath = malformedPath,
            OutputPath = repairedPath,
            FileConflict = OfficeFileConflictPolicy.Fail
        });

        Assert.True(plan.Succeeded, plan.Summary);
        Assert.True(plan.HealthReport!.Verified, plan.Summary);
        Assert.Equal("True", plan.HealthReport.Metrics["canCreateRepairArtifact"]);
        Assert.Equal("FullRewrite", plan.HealthReport.Metrics["canonicalMutationMode"]);
        Assert.True(repair.Succeeded, repair.Summary);
        Assert.True(repair.HealthReport!.Verified);
        Assert.True(File.Exists(repairedPath));
    }

    [Fact]
    public async Task RepairPlanIncludesTheConfiguredOutputBudgetInExecutionFeasibility() {
        using var scope = new TestDirectory();
        string validPath = CreatePdf(scope.Path, "valid.pdf");
        string malformedPath = Path.Combine(scope.Path, "malformed.pdf");
        string raw = Encoding.Latin1.GetString(await File.ReadAllBytesAsync(validPath));
        string malformed = Regex.Replace(raw, "startxref\\r?\\n\\d+", "startxref\n0", RegexOptions.CultureInvariant);
        await File.WriteAllBytesAsync(malformedPath, Encoding.Latin1.GetBytes(malformed));

        OfficeWorkflowResult plan = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.RepairPlan,
            InputPath = malformedPath,
            Limits = new OfficeOperationLimits {
                MaxInputBytes = 16L * 1024L * 1024L,
                MaxOutputBytes = 128L
            }
        });

        Assert.True(plan.Succeeded, plan.Summary);
        Assert.False(plan.HealthReport!.Verified);
        Assert.Equal("False", plan.HealthReport.Metrics["canCreateRepairArtifact"]);
        Assert.NotEmpty(plan.HealthReport.Metrics["repairArtifactFeasibilityBlocker"]);
    }

    [Fact]
    public async Task SanitizeStopsWhileSerializingAtTheConfiguredOutputLimit() {
        using var scope = new TestDirectory();
        string input = CreatePdf(scope.Path, "source.pdf", "Sanitized content");
        string output = Path.Combine(scope.Path, "bounded-sanitized.pdf");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Sanitize,
            InputPath = input,
            OutputPath = output,
            Limits = new OfficeOperationLimits {
                MaxInputBytes = 16L * 1024L * 1024L,
                MaxOutputBytes = 128L
            }
        });

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.True(
            result.FailureKind == OfficeWorkflowFailureKind.OutputFailed,
            result.Summary + " " + string.Join(" ", result.Diagnostics.Select(static diagnostic => diagnostic.Message)));
        Assert.False(File.Exists(output));
    }

    [Fact]
    public async Task EncryptedPdfInspectionIsReportableWithoutLeakingPassword() {
        using var scope = new TestDirectory();
        string path = System.IO.Path.Combine(scope.Path, "encrypted.pdf");
        byte[] encrypted = PdfDocument.Create(
            compose => compose.Page(page => page.Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText("Protected local content"))))),
            new PdfCreateOptions().Encryption("open", "owner"))
            .ToBytes();
        await File.WriteAllBytesAsync(path, encrypted);
        var runner = new OfficeWorkflowRunner();

        OfficeWorkflowResult blocked = await runner.RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Inspect,
            InputPath = path
        });
        OfficeWorkflowResult opened = await runner.RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Inspect,
            InputPath = path,
            PdfPassword = "open"
        });

        Assert.True(blocked.Succeeded);
        Assert.True(blocked.HealthReport!.Before.HasEncryption);
        Assert.False(blocked.HealthReport.Before.CanRead);
        Assert.True(opened.Succeeded);
        Assert.True(opened.HealthReport!.Before.CanRead);
        Assert.DoesNotContain(opened.Diagnostics, diagnostic => diagnostic.Message.Contains("open", StringComparison.Ordinal));
    }

    [Fact]
    public async Task TaggedPdfInspectionPreservesTaggedStateAsTypedEvidence() {
        using var scope = new TestDirectory();
        string path = System.IO.Path.Combine(scope.Path, "tagged.pdf");
        byte[] tagged = PdfDocument.Create(
            compose => compose.Page(page => page.Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText("Tagged document"))))),
            new PdfCreateOptions().ConfigurePdfAGroundwork(PdfComplianceProfile.PdfA3A, "en-US"))
            .ToBytes();
        await File.WriteAllBytesAsync(path, tagged);

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Inspect,
            InputPath = path
        });

        Assert.True(result.Succeeded);
        Assert.True(result.HealthReport!.Before.HasTaggedContent);
    }

    [Fact]
    public async Task SignedRewriteFailureLeavesExistingDestinationUntouched() {
        using var scope = new TestDirectory();
        string path = System.IO.Path.Combine(scope.Path, "signed.pdf");
        byte[] unsigned = PdfDocument.Create(compose => compose.Page(page => page.Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText("Signed source")))))).ToBytes();
        PdfExternalSignaturePreparation preparation = PdfDocument.Load(unsigned).Security.PrepareExternalSignature(
            new PdfExternalSignatureOptions { FieldName = "Approval", ReservedSignatureContentsBytes = 512 });
        byte[] signed = preparation.Complete([0x30, 0x01, 0x00]).ToBytes();
        await File.WriteAllBytesAsync(path, signed);
        string output = System.IO.Path.Combine(scope.Path, "must-survive.pdf");
        byte[] sentinel = Encoding.UTF8.GetBytes("existing destination");
        await File.WriteAllBytesAsync(output, sentinel);

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(
            Optimize(path, output, OfficeFileConflictPolicy.Replace));

        Assert.Equal(OfficeWorkflowStatus.Failed, result.Status);
        Assert.Equal(sentinel, await File.ReadAllBytesAsync(output));
        Assert.Empty(Directory.GetFiles(scope.Path, ".*.tmp"));
    }

    [Fact]
    public async Task CompareAndSanitizeReturnExplicitBeforeAfterReports() {
        using var scope = new TestDirectory();
        string left = CreatePdf(scope.Path, "left.pdf", "Same text");
        string right = CreatePdf(scope.Path, "right.pdf", "Same text");
        string gallery = System.IO.Path.Combine(scope.Path, "comparison.html");
        var runner = new OfficeWorkflowRunner();

        OfficeWorkflowResult comparison = await runner.RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Compare,
            InputPath = left,
            ComparisonPath = right,
            OutputPath = gallery,
            FileConflict = OfficeFileConflictPolicy.Fail
        });
        OfficeWorkflowResult sanitization = await runner.RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Sanitize,
            InputPath = left,
            OutputPath = System.IO.Path.Combine(scope.Path, "sanitized.pdf"),
            FileConflict = OfficeFileConflictPolicy.Fail
        });

        Assert.True(comparison.Succeeded, comparison.Summary);
        Assert.True(comparison.HealthReport!.Verified);
        Assert.NotNull(comparison.HealthReport.After);
        Assert.True(File.Exists(gallery));
        Assert.True(sanitization.Succeeded, sanitization.Summary);
        Assert.NotNull(sanitization.HealthReport!.After);
        Assert.True(sanitization.HealthReport.Verified);
    }

    [Theory]
    [InlineData("CustomSans", "BT /F1 18 Tf 20 80 Td (Hello) Tj ET")]
    [InlineData("Helvetica", "q UnknownPaint Q")]
    public async Task IncompleteRenderingDoesNotReportAConfirmedDifference(string font, string content) {
        using var scope = new TestDirectory();
        string input = System.IO.Path.Combine(scope.Path, "incomplete.pdf");
        string gallery = System.IO.Path.Combine(scope.Path, "incomplete-comparison.html");
        await File.WriteAllTextAsync(input, string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /" + font + " >>", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF", ""
        }), System.Text.Encoding.ASCII);

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Compare,
            InputPath = input,
            ComparisonPath = input,
            OutputPath = gallery,
            FileConflict = OfficeFileConflictPolicy.Fail
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.False(result.HealthReport!.Verified);
        Assert.Equal("0", result.HealthReport.Metrics["differentPages"]);
        Assert.Equal("1", result.HealthReport.Metrics["incompletePages"]);
        Assert.Contains("comparison is incomplete", result.Summary, StringComparison.Ordinal);
        Assert.Contains("1 incomplete page", await File.ReadAllTextAsync(gallery), StringComparison.Ordinal);
    }

    [Fact]
    public async Task ComparisonAcceptsIndependentPasswordsForEncryptedInputs() {
        using var scope = new TestDirectory();
        string left = System.IO.Path.Combine(scope.Path, "left-encrypted.pdf");
        string right = System.IO.Path.Combine(scope.Path, "right-encrypted.pdf");
        await File.WriteAllBytesAsync(
            left,
            PdfDocument.Create(
                compose => compose.Page(page => page.Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText("Comparable content"))))),
                new PdfCreateOptions().Encryption("left-open", "left-owner"))
                .ToBytes());
        await File.WriteAllBytesAsync(
            right,
            PdfDocument.Create(
                compose => compose.Page(page => page.Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText("Comparable content"))))),
                new PdfCreateOptions().Encryption("right-open", "right-owner"))
                .ToBytes());

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Compare,
            InputPath = left,
            ComparisonPath = right,
            OutputPath = System.IO.Path.Combine(scope.Path, "encrypted-comparison.html"),
            FileConflict = OfficeFileConflictPolicy.Fail,
            PdfPassword = "left-open",
            ComparisonPdfPassword = "right-open"
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.True(result.HealthReport!.Before.CanRead);
        Assert.True(result.HealthReport.After!.CanRead);
        Assert.DoesNotContain(result.Diagnostics, diagnostic =>
            diagnostic.Message.Contains("left-open", StringComparison.Ordinal) ||
            diagnostic.Message.Contains("right-open", StringComparison.Ordinal));
    }

    private static OfficeWorkflowRequest Optimize(string input, string output, OfficeFileConflictPolicy policy) => new() {
        Operation = OfficeWorkflowOperation.Optimize,
        InputPath = input,
        OutputPath = output,
        FileConflict = policy
    };

    private sealed class UnderreportedLengthStream : Stream {
        private readonly MemoryStream _inner;
        private readonly long _reportedLength;

        internal UnderreportedLengthStream(byte[] bytes, long reportedLength) {
            _inner = new MemoryStream(bytes, writable: false);
            _reportedLength = reportedLength;
        }

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _reportedLength;
        public override long Position { get => _inner.Position; set => _inner.Position = value; }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, count);
        public override long Seek(long offset, SeekOrigin origin) => _inner.Seek(offset, origin);
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }

    private static string CreateInput(string root, string routeId) {
        if (routeId.StartsWith("pdf-", StringComparison.Ordinal)) return CreatePdf(root, "source.pdf");
        switch (routeId) {
            case "docx-pdf": {
                string path = System.IO.Path.Combine(root, "source.docx");
                using WordDocument document = WordDocument.Create(path);
                document.AddParagraph("OfficeIMO workflow Word source");
                document.Save();
                return path;
            }
            case "docx-epub": {
                string path = System.IO.Path.Combine(root, "source.docx");
                using WordDocument document = WordDocument.Create(path);
                document.Properties.Title = "Word book title";
                document.AddParagraph("Opening chapter").Style(WordParagraphStyle.Heading1);
                document.AddParagraph("Start of the story");
                document.AddParagraph("Closing chapter").Style(WordParagraphStyle.Heading1);
                document.AddParagraph("End of the story");
                document.Save();
                return path;
            }
            case "markdown-epub": {
                string path = System.IO.Path.Combine(root, "source.markdown");
                File.WriteAllText(path, "# Opening chapter\n\nStart of the story.\n\n# Closing chapter\n\nEnd of the story.", Encoding.UTF8);
                return path;
            }
            case "html-epub": {
                string path = System.IO.Path.Combine(root, "source.htm");
                File.WriteAllText(path, "<!doctype html><html><body><h1>Opening chapter</h1><p>Start of the story.</p><h1>Closing chapter</h1><p>End of the story.</p></body></html>", Encoding.UTF8);
                return path;
            }
            case "xlsx-pdf": {
                string path = System.IO.Path.Combine(root, "source.xlsx");
                using ExcelDocument document = ExcelDocument.Create(path);
                document.AddSheet("Data").Cell(1, 1).Value("OfficeIMO workflow Excel source");
                document.Save();
                return path;
            }
            case "pptx-pdf": {
                string path = System.IO.Path.Combine(root, "source.pptx");
                using PowerPointDocument presentation = PowerPointDocument.Create(path);
                presentation.AddSlide().AddTextBox("OfficeIMO workflow PowerPoint source",global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(500),global::OfficeIMO.OfficeLength.Points(60));
                presentation.Save();
                return path;
            }
            case "html-pdf": {
                string path = System.IO.Path.Combine(root, "source.html");
                File.WriteAllText(path, "<!doctype html><html><body><h1>OfficeIMO workflow HTML source</h1></body></html>", Encoding.UTF8);
                return path;
            }
            default:
                throw new ArgumentOutOfRangeException(nameof(routeId), routeId, "Unknown test route.");
        }
    }

    private static string CreatePdf(string root, string fileName, string text = "OfficeIMO workflow PDF source") {
        string path = System.IO.Path.Combine(root, fileName);
        PdfDocument.Create(compose => compose.Page(page => page.Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText(text)))))).Save(path);
        return path;
    }

    private static string NormalizeExtension(string extension) => extension.StartsWith('.') ? extension : "." + extension;

    private sealed class InlineProgress<T>(Action<T> report) : IProgress<T> {
        public void Report(T value) => report(value);
    }

    private sealed class TestDirectory : IDisposable {
        public TestDirectory() {
            Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "officeimo-workflows-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose() {
            try {
                Directory.Delete(Path, recursive: true);
            } catch (IOException) {
                // Test cleanup is best effort on Windows where package streams can briefly retain handles.
            } catch (UnauthorizedAccessException) {
                // Test cleanup is best effort on Windows where package streams can briefly retain handles.
            }
        }
    }
}
