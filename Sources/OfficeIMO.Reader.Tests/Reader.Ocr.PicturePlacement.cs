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
    public Task RecognizedTextKeepsTheContentAroundAPictureTogether(string body, string expected) =>
        AssertOrder(Encoding.UTF8.GetBytes("<html><body>" + string.Format(body, Picture) + "</body></html>"), "html", false, expected);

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
                string picture = @"{\pict\pngblip\picw6\pich4 " + string.Concat(Png.Select(static value => value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture))) + "}";
                return Encoding.ASCII.GetBytes(@"{\rtf1\ansi First\par Before " + picture + @" After\par " + picture + @"\par Next\par}");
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

    private static void Write(ZipArchive archive, string name, byte[] content) {
        using Stream entry = archive.CreateEntry(name).Open();
        entry.Write(content, 0, content.Length);
    }
}
