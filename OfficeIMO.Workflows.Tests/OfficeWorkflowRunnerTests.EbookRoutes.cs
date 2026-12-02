using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Workflows.Tests;

public sealed partial class OfficeWorkflowRunnerTests {
    private const string Image = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";

    [Theory]
    [InlineData("txt", "Chapter I: Arrival", "café by the river", 2)]
    [InlineData("rtf", "RTF manuscript", "A formatted manuscript", 1)]
    [InlineData("odt", "ODT manuscript", "An editable manuscript", 2)]
    public async Task ManuscriptRoutesPublishReadableChapters(string extension, string title, string openingText, int chapterCount) {
        using var root = new TestDirectory();
        string input = Path.Combine(root.Path, "manuscript." + extension);
        string output = Path.Combine(root.Path, "book.epub");
        if (extension == "txt") {
            File.WriteAllText(input, "Chapter I: Arrival\r\n\r\ncafé by the\r\nriver\r\n\r\nSecond paragraph.\r\n\r\nChapter II: Return\r\n\r\nHome.",
                Encoding.BigEndianUnicode);
        } else if (extension == "rtf") {
            File.WriteAllText(input, @"{\rtf1\ansi{\info{\title RTF manuscript}{\author Writer}}A {\b formatted} manuscript.\par}");
        } else {
            using var odt = OdtDocument.Create();
            odt.Properties.Title = title;
            odt.Properties.Creator = "Writer";
            odt.AddHeading("Opening");
            odt.AddParagraph(openingText);
            odt.AddHeading("Closing");
            odt.AddParagraph("Home.");
            await odt.SaveAsync(input);
        }

        OfficeWorkflowResult result = await ConvertAsync(input, output, extension + "-epub");
        Assert.True(result.Succeeded, result.Summary);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "conversion-output-reopened");

        EpubDocument book = EpubDocument.Load(output, new EpubLoadOptions { IncludeRawHtml = true });
        Assert.Equal(title, book.Title);
        Assert.Equal(chapterCount, book.Chapters.Count);
        Assert.Contains(openingText, book.Chapters[0].Text);
        if (extension == "txt") {
            string? first = book.Chapters[0].Html;
            Assert.Contains("<p>café by the river</p>", first);
            Assert.Contains("<p>Second paragraph.</p>", first);
            Assert.Equal(new[] { "Chapter I: Arrival", "Chapter II: Return" }, book.TableOfContents.Select(item => item.Label));
        } else {
            Assert.Equal("Writer", book.Creator);
        }
    }

    [Theory]
    [InlineData("html")]
    [InlineData("docx")]
    public async Task EpubExportKeepsReadingOrderAndReferencesAndReportsStyleLoss(string extension) {
        using var root = new TestDirectory();
        string input = Path.Combine(root.Path, "fixture.epub");
        string output = Path.Combine(root.Path, "book." + extension);
        var book = EpubPublication.Create("A publication title", "fr", "urn:fixture:book");
        book.Creator = "A book author";
        book.AddDublinCoreMetadata("description", "A publication description");
        book.AddResource("picture", "EPUB/picture.png", "image/png", Convert.FromBase64String(Image));
        book.AddStylesheet("style", "EPUB/layout.css", "p { margin: 2em; }");
        book.AddChapter("one", "EPUB/chapters/first.xhtml", "First",
            """
            <h1 id="shared">First in sequence</h1>
            <p><a href="second.xhtml#shared">Next chapter</a> <a href="second.xhtml#note" epub:type="noteref" id="note-ref">1</a></p>
            <p><a href="https://example.com/book"><span id="site">Publication site</span></a>
               <a href="second.xhtml#topic">A topic</a> <a href="#site">Site link</a></p>
            <p><img src="../picture.png" alt="Fixture image"/></p>
            """, new[] { "style" });
        book.AddChapter("two", "EPUB/chapters/second.xhtml", "Second",
            """
            <h1 id="shared">Second in sequence</h1>
            <section id="topic"><p>Targeted section text.</p></section>
            <section class="footnotes"><aside id="note" epub:type="footnote"><div>The note text.</div>
            <p><a epub:type="backlink" href="first.xhtml#note-ref">Back</a></p></aside></section>
            """);
        book.Save(input);

        string route = "epub-" + extension;
        OfficeWorkflowResult result = await ConvertAsync(input, output, route);
        Assert.True(result.Succeeded, result.Summary);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EPUB_EXPORT_STYLES_OMITTED");
        if (extension == "html") AssertHtml(output);
        else AssertDocx(output);

        string rejected = Path.Combine(root.Path, "strict." + extension);
        OfficeWorkflowResult strict = await ConvertAsync(input, rejected, route, failOnLoss: true);
        Assert.False(strict.Succeeded);
        Assert.False(File.Exists(rejected));
        Assert.Contains(strict.Diagnostics, diagnostic => diagnostic.Code == "EPUB_EXPORT_STYLES_OMITTED");
    }

    private static void AssertHtml(string path) {
        var document = HtmlConversionDocument.Parse(File.ReadAllText(path)).Document;
        Assert.Equal("A publication title", document.QuerySelector("title")!.TextContent);
        Assert.Equal("fr", document.DocumentElement!.GetAttribute("lang"));
        Assert.Equal("A book author", document.QuerySelector("meta[name='DC.creator']")!.GetAttribute("content"));
        Assert.Equal("A publication description", document.QuerySelector("meta[name='DC.description']")!.GetAttribute("content"));
        var headings = document.QuerySelectorAll("h1");
        Assert.Equal(new[] { "First in sequence", "Second in sequence" }, headings.Select(heading => heading.TextContent));
        Assert.Contains(document.QuerySelectorAll("a[href]"), link => link.TextContent == "Next chapter" &&
            link.GetAttribute("href") == "#" + headings[1].GetAttribute("id"));
        var note = document.QuerySelector("[role='doc-footnote']")!;
        Assert.Contains("The note text.", note.TextContent);
        Assert.Equal("#" + note.GetAttribute("id"), document.QuerySelector("[role='doc-noteref']")!.GetAttribute("href"));
        Assert.Equal("data:image/png;base64," + Image, document.QuerySelector("img")!.GetAttribute("src"));
        Assert.NotNull(document.QuerySelector("a[href='https://example.com/book']"));
        Assert.Equal(new[] { "First", "Second" },
            document.QuerySelectorAll("nav[aria-label='Contents'] a").Select(link => link.TextContent));
    }

    private static void AssertDocx(string path) {
        using WordDocument word = WordDocument.Load(path);
        Assert.Equal("A publication title", word.Properties.Title);
        Assert.Equal("A book author", word.Properties.Creator);
        Assert.Equal("A publication description", word.Properties.Description);
        Assert.Equal("urn:fixture:book", word.CustomProperties["EPUB identifier"].Value);
        Assert.Equal("fr", word.Settings.Language);
        using var archive = ZipFile.OpenRead(path);
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        using Stream body = archive.GetEntry("word/document.xml")!.Open();
        XElement document = XElement.Load(body);
        var headings = document.Descendants(w + "p").Where(paragraph =>
            (string?)paragraph.Element(w + "pPr")?.Element(w + "pStyle")?.Attribute(w + "val") == "Heading1").ToArray();
        Assert.Equal(new[] { "First in sequence", "Second in sequence" },
            headings.Select(heading => string.Concat(heading.Descendants(w + "t").Select(text => text.Value))));
        string? anchor = (string?)document.Descendants(w + "hyperlink").First(link =>
            link.Descendants(w + "t").Any(text => text.Value == "Next chapter")).Attribute(w + "anchor");
        Assert.NotNull(anchor);
        Assert.Contains(headings[1].Descendants(w + "bookmarkStart"), bookmark => (string?)bookmark.Attribute(w + "name") == anchor);
        string? sectionAnchor = (string?)document.Descendants(w + "hyperlink").First(link =>
            link.Descendants(w + "t").Any(text => text.Value == "A topic")).Attribute(w + "anchor");
        Assert.NotNull(sectionAnchor);
        Assert.Contains(document.Descendants(w + "bookmarkStart"), bookmark => (string?)bookmark.Attribute(w + "name") == sectionAnchor);
        Assert.Single(document.Descendants(w + "footnoteReference"));
        using Stream notes = archive.GetEntry("word/footnotes.xml")!.Open();
        Assert.Contains(XElement.Load(notes).Descendants(w + "t"), text => text.Value == "The note text.");
        XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace relationId = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        Assert.Contains(document.Descendants(w + "hyperlink"), link => link.Attribute(relationId + "id") != null &&
            link.Descendants(w + "t").Any(text => text.Value == "Publication site"));
        string imageId = (string)Assert.Single(document.Descendants(drawing + "blip")).Attribute(relationId + "embed")!;
        XNamespace packageRelations = "http://schemas.openxmlformats.org/package/2006/relationships";
        using Stream relationships = archive.GetEntry("word/_rels/document.xml.rels")!.Open();
        XElement relationship = Assert.Single(XElement.Load(relationships).Elements(packageRelations + "Relationship"),
            item => (string?)item.Attribute("Id") == imageId);
        var target = new Uri(new Uri("http://fixture/word/document.xml"), (string)relationship.Attribute("Target")!);
        using Stream source = archive.GetEntry(target.AbsolutePath.TrimStart('/'))!.Open();
        using var actual = new MemoryStream();
        source.CopyTo(actual);
        Assert.Equal(Convert.FromBase64String(Image), actual.ToArray());
    }

    private static Task<OfficeWorkflowResult> ConvertAsync(string input, string output, string route, bool failOnLoss = false) =>
        new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            InputPath = input, OutputPath = output, ConversionRouteId = route, ConversionOptions = new OfficeConversionOptions { FailOnLoss = failOnLoss }
        });
}
