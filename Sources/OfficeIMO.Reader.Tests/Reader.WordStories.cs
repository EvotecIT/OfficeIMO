using System.IO.Compression;
using System.Text;
using OfficeIMO.Reader.Word;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>Content of a Word document outside its plain paragraphs reaches the chunks.</summary>
public sealed class ReaderWordStoriesTests {
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    [Theory]
    [InlineData(ReaderProjection.Full)]
    [InlineData(ReaderProjection.TextAndMetadata)]
    [InlineData(ReaderProjection.Text)]
    public void EmbeddedFilesAreReadWhereTheyStand(ReaderProjection projection) {
        byte[] source = Docx(Paragraph("Before") + "<w:altChunk r:id=\"html\"/><w:altChunk r:id=\"rtf\"/><w:altChunk r:id=\"odd\"/>" + Paragraph("After"),
            Part("html", "aFChunk", "a.html", "text/html", "<html><body><p>From a page</p></body></html>"),
            Part("rtf", "aFChunk", "b.rtf", "application/rtf", "{\\rtf1\\ansi From a letter}"),
            Part("odd", "aFChunk", "c.odd", "application/x-odd", "?"));

        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(source, "offer.docx", new ReaderOptions { Projection = projection });

        string[] expected = { "Before", "From a page", "From a letter", "After" };
        Assert.Equal(expected, Lines(result.GetText()));
        Assert.Equal(expected, result.Chunks.Select(chunk => chunk.Text.Trim()).Where(text => text.Length > 0));
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Message.Contains("application/x-odd"));
    }

    [Fact]
    public void EmbeddedTextKeepsLongWordsAndTableHeaders() {
        string word = new string('x', 300);
        string cell(string text) => "<w:tc>" + Paragraph(text) + "</w:tc>";
        byte[] table = Docx("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr>" + cell("Region") + cell("Amount") + "</w:tr><w:tr>" + cell("North") + cell("5") + "</w:tr></w:tbl>");
        byte[] source = Docx("<w:altChunk r:id=\"text\"/><w:altChunk r:id=\"table\"/>",
            Part("text", "aFChunk", "a.txt", "text/plain", word),
            Part("table", "aFChunk", "b.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", Latin1.GetString(table)));

        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(source, "offer.docx", new ReaderOptions { MaxChars = 256 });

        Assert.Equal(new[] { word, "Region\tAmount", "North\t5" }, Lines(result.GetText()));
    }

    [Fact]
    public void HeadersAndFootersAreInTheChunksOnce() {
        string section = "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"head\"/><w:footerReference w:type=\"default\" r:id=\"foot\"/></w:sectPr>";
        byte[] source = Docx(Paragraph("One") + "<w:p><w:pPr>" + section + "</w:pPr></w:p>" + Paragraph("Two") + section,
            Part("head", "header", "h.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml", Story("hdr", Paragraph("Offer 2027-15"))),
            Part("foot", "footer", "f.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml", Story("ftr", "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>" + Paragraph("Example Ltd") + "</w:tc></w:tr></w:tbl>" + Paragraph("Page"))));

        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(source, "offer.docx");

        Assert.Equal(new[] { "One", "Offer 2027-15", "Example Ltd" + Environment.NewLine + "Page", "Two" }, result.Chunks.Select(chunk => chunk.Text));
        Assert.Equal(new[] { "header", "footer" }, result.Chunks.Skip(1).Take(2).Select(chunk => chunk.Location.SourceBlockKind));
    }

    [Theory]
    [InlineData("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> HYPERLINK \"https://example.com/terms\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>the terms</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>")]
    [InlineData("<w:fldSimple w:instr=\" HYPERLINK &quot;https://example.com/terms&quot; \\* MERGEFORMAT \"><w:r><w:t>the terms</w:t></w:r></w:fldSimple>")]
    [InlineData("<w:fldSimple w:instr=\" HYPERLINK &quot;https://example.com/terms&quot; \"><w:r><w:t>the terms</w:t></w:r></w:fldSimple>")]
    public void LinksWrittenAsFieldsKeepTheirTarget(string field) {
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(Docx("<w:p><w:r><w:t xml:space=\"preserve\">See </w:t></w:r>" + field + "</w:p>"), "offer.docx");

        OfficeDocumentLink link = Assert.Single(result.Links);
        Assert.Equal(("the terms", "https://example.com/terms"), (link.Text, link.Uri));
        Assert.Equal("See [the terms](https://example.com/terms)", Assert.Single(result.Chunks).Markdown);
    }

    [Fact]
    public void TextAfterALinkInTheRunThatEndsItIsNoLink() {
        string field(string target, string text) => "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText> HYPERLINK \"https://example.com/" + target + "\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>" + text + "</w:t></w:r>";
        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(Docx("<w:p>" + field("a", "first") + "<w:r><w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> and </w:t></w:r>"
            + field("b", "second") + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>"), "offer.docx");

        Assert.Equal(new[] { "first https://example.com/a", "second https://example.com/b" }, result.Links.Select(link => link.Text + " " + link.Uri));
        Assert.Equal("[first](https://example.com/a) and [second](https://example.com/b)", Assert.Single(result.Chunks).Markdown);
    }

    [Theory]
    [InlineData("Art. %1", "Art. 5 Payment")]
    [InlineData("%1.", "1. Payment")]
    public void AListNumberThatMarkdownCannotShowIsWrittenAsText(string pattern, string expected) {
        string numbering = "<w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"5\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\""
            + pattern + "\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        byte[] source = Docx("<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>Payment</w:t></w:r></w:p>",
            Part("num", "numbering", "numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml", numbering));

        Assert.Equal(expected, Assert.Single(ReaderTestReaders.All.ReadDocument(source, "contract.docx").Chunks).Markdown);
    }

    /// <summary>Carries the bytes of a package as text, one character each.</summary>
    private static readonly Encoding Latin1 = Encoding.GetEncoding(28591);

    private static string[] Lines(string text) => text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);

    private static string Paragraph(string text) => "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>";

    private static string Story(string name, string content) =>
        "<w:" + name + " xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" + content + "</w:" + name + ">";

    private static (string Id, string Type, string Name, string ContentType, string Content) Part(string id, string type, string name, string contentType, string content) =>
        (id, type, name, contentType, content);

    private static byte[] Docx(string body, params (string Id, string Type, string Name, string ContentType, string Content)[] parts) {
        using var package = new MemoryStream();
        using (var archive = new ZipArchive(package, ZipArchiveMode.Create, leaveOpen: true)) {
            Write("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
                + string.Concat(parts.Select(part => "<Override PartName=\"/word/" + part.Name + "\" ContentType=\"" + part.ContentType + "\"/>")) + "</Types>");
            Write("_rels/.rels", Related(("doc", "officeDocument", "word/document.xml")));
            Write("word/document.xml", "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"" + Relationships + "\"><w:body>" + body + "</w:body></w:document>");
            Write("word/_rels/document.xml.rels", Related(parts.Select(part => (part.Id, part.Type, part.Name)).ToArray()));
            foreach (var part in parts) Write("word/" + part.Name, part.Content);

            void Write(string name, string content) {
                using var writer = new StreamWriter(archive.CreateEntry(name).Open(), name.EndsWith(".docx", StringComparison.Ordinal) ? Latin1 : new UTF8Encoding(false));
                writer.Write(content);
            }
        }
        return package.ToArray();
    }

    private static string Related(params (string Id, string Type, string Target)[] targets) =>
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        + string.Concat(targets.Select(target => "<Relationship Id=\"" + target.Id + "\" Type=\"" + Relationships + "/" + target.Type + "\" Target=\"" + target.Target + "\"/>")) + "</Relationships>";
}
