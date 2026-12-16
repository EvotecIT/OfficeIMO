using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public class HtmlWordToHtmlAltChunks {
    [Fact]
    public void HtmlChunkIsWrittenInPlaceWithoutItsScriptsHandlersOrStyleSheet() {
        const string chunk = "<html><head><title>Chunk</title><style>p{color:red}</style><script>alert(1)</script></head>" +
            "<body><p id=\"top\" onclick=\"alert(2)\" style=\"color:blue\">Imported <a href=\"javascript:alert(3)\">unsafe</a> " +
            "<a href=\"#top\">back</a> <a href=\"https://example.com/\">site</a></p><iframe src=\"https://example.com/\"></iframe></body></html>";
        using WordDocument document = CreateWithChunk(AlternativeFormatImportPartType.Html, System.Text.Encoding.UTF8.GetBytes(chunk));
        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        IDocument html = new HtmlParser().ParseDocument(result.RequireValue());
        IElement chunkElement = AssertChunkBetweenParagraphs(html);
        IElement paragraph = Assert.Single(chunkElement.QuerySelectorAll("p"));
        Assert.Equal("Imported unsafe back site", paragraph.TextContent);
        Assert.Null(paragraph.GetAttribute("onclick"));
        Assert.Equal("color:blue", paragraph.GetAttribute("style"));
        Assert.Empty(chunkElement.QuerySelectorAll("script,style,iframe,title"));
        Assert.Empty(html.QuerySelectorAll("a[href^='javascript']"));
        string scopedId = paragraph.GetAttribute("id")!;
        Assert.NotEqual("top", scopedId);
        Assert.NotNull(chunkElement.QuerySelector("a[href='#" + scopedId + "']"));
        Assert.NotNull(chunkElement.QuerySelector("a[href='https://example.com/']"));
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "word-alt-chunk-active-content-removed");
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "word-alt-chunk-styles-dropped");
    }

    [Fact]
    public void PlainTextChunkBecomesOneParagraphPerLine() {
        using WordDocument document = CreateWithChunk(AlternativeFormatImportPartType.TextPlain,
            System.Text.Encoding.UTF8.GetBytes("First line\r\n\r\n<b>Third</b> line\r\n"));

        IElement chunkElement = AssertChunkBetweenParagraphs(new HtmlParser().ParseDocument(document.ToHtml()));

        Assert.Equal(new[] { "First line", "", "<b>Third</b> line" }, chunkElement.QuerySelectorAll("p").Select(_ => _.TextContent));
        Assert.Empty(chunkElement.QuerySelectorAll("b"));
    }

    [Fact]
    public void WordChunkIsConvertedWithTheDocument() {
        byte[] inner;
        using (WordDocument innerDocument = WordDocument.Create()) {
            innerDocument.AddParagraph("Inner").Bold = true;
            innerDocument.AddParagraph("text");
            using var stream = new MemoryStream();
            innerDocument.Save(stream);
            inner = stream.ToArray();
        }
        using WordDocument document = CreateWithChunk(AlternativeFormatImportPartType.WordprocessingML, inner);

        IElement chunkElement = AssertChunkBetweenParagraphs(new HtmlParser().ParseDocument(document.ToHtml()));

        Assert.Equal(new[] { "Inner", "text" }, chunkElement.QuerySelectorAll("p").Select(_ => _.TextContent));
        Assert.Empty(chunkElement.QuerySelectorAll("html,head,body,style"));
    }

    [Fact]
    public void ChunkInAFormatTheConverterDoesNotReadIsReported() {
        using WordDocument document = CreateWithChunk(AlternativeFormatImportPartType.Rtf,
            System.Text.Encoding.ASCII.GetBytes(@"{\rtf1\ansi Rich text\par}"));
        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        IDocument html = new HtmlParser().ParseDocument(result.RequireValue());
        Assert.Empty(html.QuerySelectorAll(".word-alt-chunk"));
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "word-alt-chunk-not-converted");
    }

    // A document of "Before" and "After" with the chunk between them, written through the Open XML SDK
    // so the chunk's bytes are exactly what the test gives.
    private static WordDocument CreateWithChunk(PartTypeInfo partType, byte[] content) {
        var stream = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            source.AddParagraph("Before");
            source.AddParagraph("After");
            source.Save(stream);
        }
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
            MainDocumentPart main = package.MainDocumentPart!;
            AlternativeFormatImportPart part = main.AddAlternativeFormatImportPart(partType);
            using (var data = new MemoryStream(content)) part.FeedData(data);
            Paragraph before = main.Document!.Body!.Elements<Paragraph>().First();
            before.InsertAfterSelf(new AltChunk { Id = main.GetIdOfPart(part) });
        }
        stream.Position = 0;
        return WordDocument.Load(stream);
    }

    private static IElement AssertChunkBetweenParagraphs(IDocument html) {
        IElement chunkElement = Assert.Single(html.QuerySelectorAll(".word-alt-chunk"));
        Assert.Equal("Before", chunkElement.PreviousElementSibling?.TextContent);
        Assert.Equal("After", chunkElement.NextElementSibling?.TextContent);
        return chunkElement;
    }
}
