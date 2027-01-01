using System.IO.Compression;
using System.Text;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader.Html;
using OfficeIMO.Reader.Xml;
using OfficeIMO.Visio;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>Content that has to stay whole and in its place when a reader splits it into chunks.</summary>
public sealed class ReaderSplitContentTests {
    private const int MaxChars = 256;
    // One character before the first emoji puts the limit between the two halves of another one.
    private static readonly string Emoji = "a" + string.Concat(Enumerable.Repeat("\U0001F600", 300));
    private static readonly string Url = "https://example.com/" + string.Concat(Enumerable.Range(0, 200).Select(static index => index.ToString("D3")));

    public static TheoryData<string> SplittingFormats => new() { "page.html", "notes.adoc", "drawing.vsdx", "book.epub", "body.eml", "attachment.eml", "html-body.eml", "contact.vcf",
        "report.docx", "slides.pptx", "report.odt", "report.rtf", "report.tex" };

    [Theory]
    [MemberData(nameof(SplittingFormats))]
    public void WordLongerThanAChunkStaysWhole(string name) {
        // Source text is shown in code blocks, and the literal text of LaTeX is escaped for Markdown.
        bool hasPlainMarkdown = name is not ("html-body.eml" or "contact.vcf" or "report.tex");
        foreach (string word in new[] { Emoji, Url })
        foreach (ReaderProjection projection in name.StartsWith("report.") && name != "report.tex" || name == "slides.pptx"
                     ? new[] { ReaderProjection.Full, ReaderProjection.TextAndMetadata } : new[] { ReaderProjection.Full }) {
            OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(Create(name, word), name, new ReaderOptions { MaxChars = MaxChars, Projection = projection });

            Assert.True(result.Chunks.Count > 1);
            Assert.All(result.Chunks, static chunk => {
                AssertCompleteCharacters(chunk.Text);
                AssertCompleteCharacters(chunk.Markdown ?? string.Empty);
            });
            // The lines of a contact are folded with a space.
            Assert.Contains(word, name == "contact.vcf" ? result.GetText().Replace("\n ", "") : result.GetText());
            if (projection == ReaderProjection.Full && hasPlainMarkdown) Assert.Contains(word, result.Markdown);
        }
    }

    [Theory]
    [InlineData("<v>AB<![CDATA[12]]>CD</v>", "AB12CD")]
    [InlineData("<v>AB<!-- note -->CD</v>", "ABCD")]
    [InlineData("<v>AB<?target data?>CD</v>", "ABCD")]
    [InlineData("<v>one <![CDATA[two]]></v>", "one two")]
    [InlineData("<v>before<b>bold</b>AB<!-- note -->CD</v>", "before")]
    [InlineData("<v>A<b>bold</b>AB<!-- note -->CD</v>", "ABCD")]
    public void AdjacentXmlTextIsJoinedAsWritten(string xml, string expected) {
        // The limit is the exact length of the longest value, so only real characters may count.
        var options = new ReaderXmlOptions { MaxScalarLength = expected.Length };
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddXmlHandler(options).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(Encoding.UTF8.GetBytes(xml), "values.xml");

        Assert.Contains(result.Tables.SelectMany(static table => table.Rows), row => row.Contains(expected));
    }

    [Fact]
    public void HtmlTableBelongsToTheSectionThatHoldsIt() {
        const string html = "<h1>First</h1><p>Intro</p><h1>Second</h1><table><tr><th>City</th></tr><tr><td>Oslo</td></tr></table>" +
            "<h1>Third</h1><table><tr><th>City</th></tr><tr><td>Rome</td></tr></table>";

        IReadOnlyList<ReaderChunk> chunks = HtmlReaderAdapter.ReadContent(html).ToArray();
        AssertPlaces(chunks);
        AssertPlaces(HtmlReaderAdapter.ReadContentDocument(html, "page.html").Chunks);

        static void AssertPlaces(IReadOnlyList<ReaderChunk> chunks) => Assert.Equal(
            new[] { "First: ", "Second: Oslo", "Third: Rome" },
            chunks.Select(static chunk => chunk.Location.HeadingPath + ": " + string.Concat((chunk.Tables ?? Array.Empty<ReaderTable>()).Select(static table => table.Rows[0][0]))));
    }

    [Fact]
    public void NestedHtmlTableDoesNotMoveTheTablesAfterIt() {
        const string html = "<h1>First</h1><table><tr><th>City</th></tr><tr><td>Oslo<table><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table></td></tr></table>" +
            "<h1>Second</h1><table><tr><th>City</th></tr><tr><td>Rome</td></tr></table>";

        IReadOnlyList<ReaderChunk> chunks = HtmlReaderAdapter.ReadContentDocument(html, "page.html").Chunks;

        Assert.Equal(new[] { "First", "Second" }, chunks.Select(static chunk => chunk.Location.HeadingPath));
        Assert.Equal(new[] { 2, 1 }, chunks.Select(static chunk => chunk.Tables!.Count));
        Assert.Equal("Rome", chunks[1].Tables![0].Rows[0][0]);
    }

    [Fact]
    public void HashInsideHtmlCodeIsNotAHeadingAndPipesAreNotATable() {
        const string html = "<h1>Script</h1><pre><code>echo start\n# fake\n| a | b |\n| --- | --- |\n| 1 | 2 |\n```\n# fake too\n</code></pre><h2>Next</h2><p>End</p>";

        ReaderChunk[] chunks = HtmlReaderAdapter.ReadContent(html).ToArray();

        Assert.Equal(new[] { "Script", "Script > Next" }, chunks.Select(static chunk => chunk.Location.HeadingPath));
        Assert.Contains("# fake too", chunks[0].Text);
        Assert.All(chunks, static chunk => Assert.Null(chunk.Tables));
    }

    private static void AssertCompleteCharacters(string text) {
        for (int index = 0; index < text.Length; index++) {
            if (!char.IsSurrogate(text[index])) continue;
            Assert.True(char.IsHighSurrogate(text[index]) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1]), "A character is cut at " + index + ".");
            index++;
        }
    }

    private static byte[] Create(string name, string word) {
        switch (name) {
            case "page.html": return Encoding.UTF8.GetBytes("<meta charset=utf-8><p>" + word + "</p>");
            case "notes.adoc": return Encoding.UTF8.GetBytes(word + "\n");
            case "contact.vcf": return Encoding.UTF8.GetBytes("BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Ann\r\nNOTE:" + word + "\r\nEND:VCARD\r\n");
            case "body.eml": return Encoding.UTF8.GetBytes("Subject: Link\r\nContent-Type: text/plain; charset=utf-8\r\nContent-Transfer-Encoding: 8bit\r\n\r\n" + word + "\r\n");
            case "html-body.eml": return Encoding.UTF8.GetBytes("Subject: Link\r\nContent-Type: text/html; charset=utf-8\r\nContent-Transfer-Encoding: 8bit\r\n\r\n<p>" + word + "</p>\r\n");
            case "attachment.eml":
                return Encoding.UTF8.GetBytes("Subject: Link\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=X\r\n\r\n--X\r\nContent-Type: text/plain\r\n\r\nSee file\r\n" +
                    "--X\r\nContent-Type: text/plain; charset=utf-8\r\nContent-Transfer-Encoding: 8bit\r\nContent-Disposition: attachment; filename=link.notes\r\n\r\n" + word + "\r\n--X--\r\n");
            case "report.tex": return Encoding.UTF8.GetBytes("\\documentclass{article}\n\\begin{document}\n" + word + "\n\\end{document}\n");
            case "report.rtf": return Encoding.ASCII.GetBytes("{\\rtf1\\ansi " + string.Concat(word.Select(static character => character < 128 ? character.ToString() : "\\u" + (short)character + "?")) + "\\par}");
            case "report.docx": {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph(word);
                return document.ToBytes();
            }
            case "slides.pptx": {
                using PowerPointDocument document = PowerPointDocument.Create();
                document.AddSlide().AddTextBox(word);
                return document.ToBytes();
            }
            case "report.odt": {
                OdtDocument document = OdtDocument.Create();
                document.AddParagraph(word);
                return document.ToBytes();
            }
            case "drawing.vsdx": {
                using var stream = new MemoryStream();
                VisioDocument document = VisioDocument.Create(stream);
                document.AddPage("Page", OfficeLength.Inches(8), OfficeLength.Inches(5)).AddRectangle(OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(1), OfficeLength.Inches(1), word);
                document.Save();
                return stream.ToArray();
            }
            default: {
                using var stream = new MemoryStream();
                using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
                    Write("mimetype", "application/epub+zip");
                    Write("META-INF/container.xml", "<container version=\"1.0\" xmlns=\"urn:oasis:names:tc:opendocument:xmlns:container\"><rootfiles><rootfile full-path=\"book.opf\" media-type=\"application/oebps-package+xml\"/></rootfiles></container>");
                    Write("book.opf", "<package version=\"3.0\" xmlns=\"http://www.idpf.org/2007/opf\"><metadata/><manifest><item id=\"c\" href=\"c.xhtml\" media-type=\"application/xhtml+xml\"/></manifest><spine><itemref idref=\"c\"/></spine></package>");
                    Write("c.xhtml", "<html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>One</title></head><body><p>" + word + "</p></body></html>");
                    void Write(string path, string content) {
                        using var writer = new StreamWriter(archive.CreateEntry(path).Open(), new UTF8Encoding(false));
                        writer.Write(content);
                    }
                }
                return stream.ToArray();
            }
        }
    }
}
