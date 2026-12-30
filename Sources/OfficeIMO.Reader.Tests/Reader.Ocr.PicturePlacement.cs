using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Ocr;
using OfficeIMO.OpenDocument;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Rtf;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Recognized text is read where the picture stands, in every text a result offers.</summary>
public sealed class ReaderOcrPicturePlacementTests {
    private static readonly byte[] Png = new OfficeRasterImage(6, 4, OfficeColor.White).ToBytes(OfficeImageExportFormat.Png);
    private static readonly string RtfPicture = @"{\pict\pngblip\picw6\pich4 " + string.Concat(Png.Select(static value => value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture))) + "}";
    private static readonly string Picture = "<img src=\"data:image/png;base64," + Convert.ToBase64String(Png) + "\"/>";

    [Theory]
    [InlineData("docx", false)]
    [InlineData("html", false)]
    [InlineData("rtf", false)]
    [InlineData("odt", false)]
    [InlineData("epub", false)]
    [InlineData("xlsx", false)]
    [InlineData("docx", true)]
    [InlineData("html", true)]
    public Task RecognizedTextStandsWhereThePictureIs(string format, bool inArchive) =>
        AssertOrder(CreateFile(format), format, inArchive, "First Before Seen1 After Seen2 Next");

    [Theory]
    [InlineData("<p>Before <a href=\"https://example.com/\">{0}</a> After</p>", "Before Seen1 After")]
    [InlineData("<p>Before {0} After {0} Next</p>", "Before Seen1 After Seen2 Next")]
    [InlineData("{0}<p>After</p>", "Seen1 After")]
    // Text must not break a list item, a table or a quotation.
    [InlineData("<ul><li>Before {0} After</li><li>Next</li></ul>", "Before After Seen1 Next")]
    [InlineData("<h2>Before {0} After</h2><p>Next</p>", "Before After Seen1 Next")]
    [InlineData("<table><tr><td>Before {0}</td><td>After</td></tr></table><p>Next</p>", "Before After Seen1 Next")]
    [InlineData("<blockquote><p>Before {0} After</p></blockquote><p>Next</p>", "Before After Seen1 Next")]
    // The picture stands on a later line of the block.
    [InlineData("<ul><li>Before<br/>{0} After</li><li>Next</li></ul>", "Before After Seen1 Next")]
    [InlineData("<ol><li><p>Before</p><p>{0} After</p></li></ol><p>Next</p>", "Before After Seen1 Next")]
    [InlineData("<blockquote><p>Before<br/>{0} After</p></blockquote><p>Next</p>", "Before After Seen1 Next")]
    // Formatted text stays whole, also when it starts on an earlier line.
    [InlineData("<p><del>Before {0} After</del></p><p>Next</p>", "Before After Seen1 Next")]
    [InlineData("<p><mark>Before {0} After</mark></p><p>Next</p>", "Before After Seen1 Next")]
    [InlineData("<p><em>Before {0} After</em></p><p>Next</p>", "Before After Seen1 Next")]
    [InlineData("<p><u>Before {0} After</u></p><p>Next</p>", "Before After Seen1 Next")]
    [InlineData("<p><strong>Before<br/>{0} After</strong></p><p>Next</p>", "Before After Seen1 Next")]
    [InlineData("<p><del>Before</del> a_b {0} After</p><p>Next</p>", "Before Seen1 After Next")]
    // Markdown shown as text is no picture.
    [InlineData("<pre>![](data:image/png;base64,AAAA)</pre><p>Before {0} After</p>", "Before Seen1 After")]
    [InlineData("<p><code>![](data:image/png;base64,AAAA)</code></p><p>Before {0} After</p>", "Before Seen1 After")]
    [InlineData("<p>![](data:image/png;base64,AAAA)</p><p>Before {0} After</p>", "Before Seen1 After")]
    public Task RecognizedTextKeepsTheContentAroundAPictureTogether(string body, string expected) =>
        AssertOrder(Encoding.UTF8.GetBytes("<html><body>" + string.Format(body, Picture) + "</body></html>"), "html", false, expected);

    /// <summary>The marks of code can be longer than a chunk.</summary>
    [Theory]
    [InlineData(255)]
    [InlineData(600)]
    public Task RecognizedTextStandsWhereThePictureIsBehindALongRunOfBackticks(int length) =>
        AssertOrder(Encoding.UTF8.GetBytes("<html><body><p><code>" + new string('`', length) + "</code></p><p>Before " + Picture + " After</p></body></html>"),
            "html", false, "Before Seen1 After", new ReaderOptions { MaxChars = 256 });

    /// <summary>A line that starts with code can be longer than a chunk, so its second mark stands in the next one.</summary>
    [Fact]
    public Task RecognizedTextStandsWhereThePictureIsBehindALongLineThatStartsWithCode() =>
        AssertOrder(Encoding.UTF8.GetBytes("<html><body><p><code>" + new string('a', 300) + "``x</code></p><p>Before " + Picture + " After</p></body></html>"),
            "html", false, "Before Seen1 After", new ReaderOptions { MaxChars = 256 });

    /// <summary>Fenced code ends the first chunk at its opening line, and its text can hold backticks.</summary>
    [Fact]
    public Task RecognizedTextStandsWhereThePictureIsBehindCodeThatIsCutAtItsFirstLine() =>
        AssertOrder(Encoding.UTF8.GetBytes("<html><body><pre><code>" + new string('a', 254) + "\n`![](data:image/png;base64,AAAA)</code></pre><p>Before " + Picture + " After</p></body></html>"),
            "html", false, "Before Seen1 After", new ReaderOptions { MaxChars = 256 });

    /// <summary>The address of the first picture leads out of the book.</summary>
    [Fact]
    public Task APictureOutsideTheBookDoesNotStopReading() =>
        AssertOrder(OfficeIMO.OpenDocument.Testing.OdfTestPackageRewriter.Rewrite(CreateFile("epub"), static (name, content) => name == "OEBPS/a.xhtml"
            ? Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(content).Replace("<p>First</p>", "<p>First <img src=\"../../../missing.png\"/></p>").Replace("p1.png", "data:image/png;base64," + Convert.ToBase64String(Png)))
            : name == "OEBPS/content.opf" ? Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(content).Replace("<item id=\"p1\" href=\"p1.png\" media-type=\"image/png\"/>", string.Empty)) : content),
            "epub", false, "First Before Seen2 After Seen1 Next");

    /// <summary>The Markdown leaves out a picture in preformatted text, so there it follows the chunk.</summary>
    [Fact]
    public async Task RecognizedTextDoesNotTakeThePlaceOfAnotherEmbeddedPicture() {
        string other = Picture.Replace(Convert.ToBase64String(Png), Convert.ToBase64String(new OfficeRasterImage(5, 3, OfficeColor.Black).ToBytes(OfficeImageExportFormat.Png)));
        int calls = 0;
        OfficeDocumentReadResult result = (await OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(
            Encoding.UTF8.GetBytes("<html><body><pre>First " + other + "</pre><p>Before " + Picture + " After</p></body></html>"), "document.html")
            .ApplyOcrAsync(new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult { Text = "Seen" + ++calls })))).Document;

        Assert.Equal("First Seen1 Before Seen2 After", Words(result.GetText()));
        Assert.Equal("First Before Seen2 After Seen1", Words(result.Markdown!));

        static string Words(string text) => string.Join(" ", Regex.Matches(text, "First|Before|Seen[0-9]|After").Cast<Match>().Select(static match => match.Value));
    }

    /// <summary>A check box shows its state in place of the result, so nothing in the result has a place in the text.</summary>
    [Fact]
    public async Task RecognizedTextOfAPictureHiddenByACheckBoxDoesNotCutTheTextBehindIt() {
        byte[] file = Encoding.ASCII.GetBytes(@"{\rtf1\ansi X{\field{\*\fldinst FORMCHECKBOX {\*\formfield{\fftype1\ffres1}}}{\fldrslt AB" + RtfPicture + @"CD}}Z12345\par}");
        OfficeDocumentReadResult result = (await OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(file, "document.rtf")
            .ApplyOcrAsync(new DelegateOcrEngine("fixture", static (_, _) => Task.FromResult(new OcrResult { Text = "Seen" })))).Document;

        Assert.Equal(new[] { "X\u2612Z12345", "Seen" }, result.Chunks.Select(static chunk => chunk.Text.Trim()));
    }

    /// <summary>A host can recognize one picture after the other and apply each result when it has it.</summary>
    [Theory]
    [InlineData("html", "0 1 2")]
    [InlineData("html", "2 1 0")]
    [InlineData("html", "1 0 2")]
    [InlineData("rtf", "0 1 2")]
    [InlineData("rtf", "2 0 1")]
    // Pictures next to each other have the same place in the text.
    [InlineData("html", "0 1 2", "Before {0}{0}{0} After")]
    [InlineData("html", "2 1 0", "Before {0}{0}{0} After")]
    [InlineData("rtf", "0 1 2", "Before {0}{0}{0} After")]
    [InlineData("rtf", "2 1 0", "Before {0}{0}{0} After")]
    [InlineData("rtf", "1 0 2", "Before {0}{0}{0} After")]
    [InlineData("rtf", "1 2 0", "{0}{0} Middle {0} After")]
    [InlineData("rtf", "0 2 1", "{0}{0}{0} After")]
    [InlineData("rtf", "2 1 0", "{0}{0}{0} After")]
    [InlineData("rtf", "0 1 2", "Before {0}{0}{0}")]
    [InlineData("rtf", "2 0 1", "Before {0}{0}{0}")]
    [InlineData("html", "0 1 2", "<b>Before {0} {0} {0} After</b>")]
    [InlineData("html", "2 0 1", "<b>Before {0} {0} {0} After</b>")]
    // The text behind a picture reads like the text recognized in it.
    [InlineData("rtf", "0 1 2", @"Before {0}Se{0}en0\par More {0}")]
    public void RecognizedTextAppliedInSeparateCallsStandsWhereItDoesInOne(string format, string order, string text = "Before {0} Middle {0} Later1 {0}") {
        text = text.Replace("{0}", format == "html" ? Picture : RtfPicture);
        byte[] file = format == "html" ? Encoding.UTF8.GetBytes("<html><body><p>" + text + "</p><p>Next</p></body></html>")
            : Encoding.ASCII.GetBytes(@"{\rtf1\ansi " + text + @"\par Next\par}");
        OfficeDocumentReadResult source = OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(file, "document." + format);
        OfficeDocumentOcrTextResult[] results = source.OcrCandidates.Select(static (candidate, index) => new OfficeDocumentOcrTextResult { CandidateId = candidate.Id, Text = "Seen" + index }).ToArray();
        Assert.Equal(3, results.Length);
        OfficeDocumentReadResult expected = source.ApplyOcrResults(results).Document;

        OfficeDocumentReadResult actual = source;
        foreach (string index in order.Split(' ')) actual = actual.ApplyOcrResults(new[] { results[int.Parse(index, System.Globalization.CultureInfo.InvariantCulture)] }).Document;

        Assert.Equal(expected.Chunks.Select(static chunk => chunk.Text), actual.Chunks.Select(static chunk => chunk.Text));
        Assert.Equal(expected.Blocks.Select(static block => block.Text), actual.Blocks.Select(static block => block.Text));
        Assert.Equal(expected.Markdown, actual.Markdown);
        Assert.Equal(expected.GetText(), actual.GetText());
        Assert.Equal(actual.Chunks.Count, actual.Chunks.Select(static chunk => chunk.Id).Distinct().Count());
        Assert.Equal(actual.Blocks.Count, actual.Blocks.Select(static block => block.Id).Distinct().Count());
        // The source keeps the places of its own text.
        Assert.Equal(expected.Markdown, source.ApplyOcrResults(results).Document.Markdown);
    }

    /// <summary>Titles and addresses can hold the marks that end a picture or link.</summary>
    [Theory]
    [InlineData("<p>Before <img title='a\"b(c)d' src='{0}'/> After</p>")]
    [InlineData("<p>Before <img title='a\"b&#39;c' src='{0}'/> After</p>")]
    [InlineData("<p>Before <a href='https://example.com/a(b)c'><img src='{0}'/></a> After</p>")]
    [InlineData("<p>Before <a href='https://example.com/' title='a)b'><img src='{0}'/></a> After</p>")]
    public async Task RecognizedTextDoesNotCutTheMarkdownOfAPicture(string body) {
        OfficeDocumentReadResult source = OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(
            Encoding.UTF8.GetBytes("<html><body>" + body.Replace("{0}", "data:image/png;base64," + Convert.ToBase64String(Png)) + "</body></html>"), "document.html");
        string markdown = source.Markdown!.Trim();

        OfficeDocumentReadResult result = (await source.ApplyOcrTreeAsync(
            new DelegateOcrEngine("fixture", static (_, _) => Task.FromResult(new OcrResult { Text = "Seen" })))).Document;

        string picture = markdown.Substring("Before ".Length, markdown.Length - "Before  After".Length);
        Assert.Equal(new[] { "Before " + picture, "Seen", "After" },
            result.Markdown!.Split(new[] { "\n\n" }, StringSplitOptions.RemoveEmptyEntries).Select(static part => part.Trim()));
        Assert.Contains(result.Chunks, chunk => chunk.Text.Trim() == "Before " + picture);
    }

    [Fact]
    public Task RecognizedTextStandsWhereThePictureIsInAnOdtParagraphWithAFormField() =>
        AssertOrder(Rewrite(CreateFile("odt"), "content.xml", static xml => {
            const string field = "<field:fieldmark xmlns:field=\"urn:openoffice:names:experimental:ooo-ms-interop:xmlns:field:1.0\" field:type=\"vnd.oasis.opendocument.field.FORMDROPDOWN\"><field:param field:name=\"Dropdown_Selected\" field:value=\"1\"/>" +
                "<field:param field:name=\"Dropdown_ListEntry\" field:value=\"No\"/><field:param field:name=\"Dropdown_ListEntry\" field:value=\"Before\"/></field:fieldmark>";
            return Regex.Replace(xml, "Before(<text:s ?/>| )", field + "$1");
        }), "odt", false, "First Before Seen1 After Seen2 Next");

    /// <summary>The blocks of a header are counted on their own, so its first block is not the first paragraph of the body.</summary>
    [Fact]
    public async Task RecognizedTextOfAPictureInAHeaderTableIsNotPutIntoTheBody() {
        using OdtDocument document = OdtDocument.Create();
        document.AddParagraph("First").AddImage(Png, OfficeLength.Points(20), OfficeLength.Points(20));
        document.AddParagraph("Next");
        document.PageLayout.Header.AddParagraph("Marker");
        string picture = string.Empty;
        byte[] file = Rewrite(document.ToBytes(), "content.xml", xml => Regex.Replace(xml, "<draw:frame.*?</draw:frame>", match => {
            picture = match.Value.Replace("<draw:frame ", "<draw:frame xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" ");
            return string.Empty;
        }, RegexOptions.Singleline));
        file = Rewrite(file, "styles.xml", xml => Regex.Replace(xml, "<text:p[^>]*>Marker</text:p>", "<table:table xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\"><table:table-column/>" +
            "<table:table-row><table:table-cell><text:p>" + picture + "</text:p></table:table-cell></table:table-row></table:table>"));

        OfficeDocumentReadResult result = (await OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(file, "document.odt")
            .ApplyOcrAsync(new DelegateOcrEngine("fixture", static (_, _) => Task.FromResult(new OcrResult { Text = "Seen" })))).Document;

        Assert.Equal(new[] { "First", "Next", "Seen" }, result.Chunks.Select(static chunk => chunk.Text));
        Assert.Equal(new[] { "First", "Next", "Seen" }, result.Markdown!.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries));
    }

    /// <summary>The text of a shape before a field is on a line of its own, which moves the text of the field.</summary>
    [Fact]
    public Task RecognizedTextStandsWhereThePictureIsInAFieldBehindAShape() =>
        AssertOrder(Encoding.ASCII.GetBytes(@"{\rtf1\ansi First {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt Side\par}}}{\field{\*\fldinst HYPERLINK ""https://example.com/""}{\fldrslt Before" +
            RtfPicture + @"After}}\par Next\par}"), "rtf", false, "First Before Seen1 After Next");

    [Fact]
    public Task RecognizedTextStandsWhereThePictureIsWhenItsAddressIsCutIntoChunks() =>
        AssertOrder(CreateFile("html"), "html", false, "First Before Seen1 After Seen2 Next", new ReaderOptions { MaxChars = 256 });

    [Fact]
    public Task RecognizedTextOfAPictureInAWordTableFollowsTheTable() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 2);
        table.Rows[0].Cells[0].Paragraphs[0].AddText("Before").AddImage(Png);
        table.Rows[0].Cells[1].Paragraphs[0].AddText("After");
        document.AddParagraph("Next");
        return AssertOrder(document.ToBytes(), "docx", false, "Before After Seen1 Next");
    }

    [Theory]
    [InlineData(8000)]
    [InlineData(12)]
    public Task RecognizedTextStandsWhereThePictureIsWhenAllBlocksAreOneChunk(int maxChars) =>
        AssertOrder(CreateFile("rtf"), "rtf", false, "First Before Seen1 After Seen2 Next", new ReaderOptions { MaxChars = maxChars },
            new OfficeDocumentReaderBuilder().AddRtfHandler(new ReaderRtfOptions { ChunkByBlock = false }).Build());

    private static async Task AssertOrder(byte[] file, string format, bool inArchive, string expected, ReaderOptions? options = null, OfficeDocumentReader? reader = null) {
        // The Markdown of a book names its pictures only when the book has a full path.
        string name = (format == "epub" ? @"C:\books\" : string.Empty) + "document." + format;
        if (inArchive) {
            using var stream = new MemoryStream();
            using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) Write(archive, name, file);
            (file, name) = (stream.ToArray(), "files.zip");
        }
        OfficeDocumentReadResult source = (reader ?? OfficeIMO.Reader.Tests.ReaderTestReaders.All).ReadDocument(file, name, options);
        string[] sourceChunks = source.Chunks.Select(static chunk => chunk.Text).ToArray();
        int calls = 0;
        var engine = new DelegateOcrEngine("fixture", (_, _) => Task.FromResult(new OcrResult { Text = "Seen" + ++calls }));

        OfficeDocumentReadResult result = (await source.ApplyOcrTreeAsync(engine)).Document;

        // A long line is cut anywhere, also inside a word.
        foreach (string text in new[] { result.GetText(), result.Markdown!, string.Concat(result.Chunks.Select(static chunk => chunk.Text)) }) {
            // A sheet does not list its pictures by their rows.
            Assert.Equal(format == "xlsx" ? expected.Replace("1", "").Replace("2", "") : expected, string.Join(" ", Regex.Matches(WithoutSpace(new[] { text }), format == "xlsx" ? "First|Before|Seen|After|Next" : "First|Before|Seen[0-9]|After|Next").Cast<Match>().Select(static match => match.Value)));
        }
        // Splitting a chunk at a picture neither loses nor repeats its text.
        Assert.Equal(WithoutSpace(sourceChunks), WithoutSpace(result.Chunks.Where(static chunk => chunk.Location.SourceBlockKind != "ocr-text").Select(static chunk => chunk.Text)));
        Assert.Equal(result.Chunks.Count, result.Chunks.Select(static chunk => chunk.Id).Distinct().Count());
        Assert.Equal(result.Blocks.Count, result.Blocks.Select(static block => block.Id).Distinct().Count());
    }

    private static string WithoutSpace(IEnumerable<string> texts) => Regex.Replace(string.Concat(texts), "\\s", string.Empty);

    /// <summary>Creates a paragraph, one with a picture in its text, a picture of its own, and another paragraph.</summary>
    private static byte[] CreateFile(string format) {
        switch (format) {
            case "docx":
                using (WordDocument document = WordDocument.Create()) {
                    document.AddParagraph("First");
                    WordParagraph paragraph = document.AddParagraph("Before ");
                    paragraph.AddText(string.Empty).AddImage(Png);
                    paragraph.AddText(" After");
                    document.AddParagraph().AddImage(Png);
                    document.AddParagraph("Next");
                    return document.ToBytes();
                }
            case "odt":
                using (OdtDocument document = OdtDocument.Create()) {
                    document.AddParagraph("First");
                    OdtParagraph paragraph = document.AddParagraph("Before ");
                    paragraph.AddImage(Png, OfficeLength.Points(20), OfficeLength.Points(20));
                    paragraph.AddText(" After");
                    document.AddParagraph().AddImage(Png, OfficeLength.Points(20), OfficeLength.Points(20));
                    document.AddParagraph("Next");
                    return document.ToBytes();
                }
            case "xlsx":
                // The rows of a long sheet are read in several chunks.
                using (ExcelDocument document = ExcelDocument.Create()) {
                    ExcelSheet sheet = document.AddSheet("Scans");
                    foreach ((int row, string text) in new[] { (1, "Text"), (2, "First"), (3, "Before"), (600, "After"), (1200, "Next") }) sheet.CellValue(row, 1, text);
                    sheet.AddImage(4, 1, Png);
                    sheet.AddImage(601, 1, Png);
                    return document.ToBytes();
                }
            case "rtf":
                return Encoding.ASCII.GetBytes(@"{\rtf1\ansi First\par Before " + RtfPicture + @" After\par " + RtfPicture + @"\par Next\par}");
            case "epub":
                using (var stream = new MemoryStream()) {
                    using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
                        Write(archive, "mimetype", Encoding.ASCII.GetBytes("application/epub+zip"));
                        Write(archive, "META-INF/container.xml", Encoding.UTF8.GetBytes("<container version=\"1.0\" xmlns=\"urn:oasis:names:tc:opendocument:xmlns:container\"><rootfiles><rootfile full-path=\"OEBPS/content.opf\" media-type=\"application/oebps-package+xml\"/></rootfiles></container>"));
                        Write(archive, "OEBPS/content.opf", Encoding.UTF8.GetBytes("<package version=\"3.0\" xmlns=\"http://www.idpf.org/2007/opf\"><manifest>" +
                            "<item id=\"a\" href=\"a.xhtml\" media-type=\"application/xhtml+xml\"/><item id=\"b\" href=\"b.xhtml\" media-type=\"application/xhtml+xml\"/>" +
                            "<item id=\"p1\" href=\"p1.png\" media-type=\"image/png\"/><item id=\"p2\" href=\"p2.png\" media-type=\"image/png\"/></manifest>" +
                            "<spine><itemref idref=\"a\"/><itemref idref=\"b\"/></spine></package>"));
                        Write(archive, "OEBPS/a.xhtml", Encoding.UTF8.GetBytes("<html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>One</title></head><body><p>First</p><p>Before <img src=\"p1.png\"/> After</p></body></html>"));
                        Write(archive, "OEBPS/b.xhtml", Encoding.UTF8.GetBytes("<html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>Two</title></head><body><img src=\"p2.png\"/><p>Next</p></body></html>"));
                        Write(archive, "OEBPS/p1.png", Png);
                        Write(archive, "OEBPS/p2.png", Png);
                    }
                    return stream.ToArray();
                }
            default:
                return Encoding.UTF8.GetBytes("<html><body><p>First</p><p>Before " + Picture + " After</p>" + Picture + "<p>Next</p></body></html>");
        }
    }

    private static byte[] Rewrite(byte[] package, string part, Func<string, string> change) => OfficeIMO.OpenDocument.Testing.OdfTestPackageRewriter.Rewrite(package,
        (name, content) => name == part ? Encoding.UTF8.GetBytes(change(Encoding.UTF8.GetString(content))) : content);

    private static void Write(ZipArchive archive, string name, byte[] content) {
        using Stream entry = archive.CreateEntry(name).Open();
        entry.Write(content, 0, content.Length);
    }
}
