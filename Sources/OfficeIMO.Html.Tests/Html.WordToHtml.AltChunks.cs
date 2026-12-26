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
    public void ImportedFormsKeepTheirTextWithoutInteractiveControls() {
        const string chunk = "<form><p>Read this</p><input><button>Send</button></form><textarea>write</textarea>";
        using var document = CreateWithChunk(AlternativeFormatImportPartType.Html, System.Text.Encoding.UTF8.GetBytes(chunk));
        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());
        var wrapper = AssertChunkBetweenParagraphs(new HtmlParser().ParseDocument(result.RequireValue()));

        Assert.Equal("Read this", wrapper.TextContent);
        Assert.Empty(wrapper.QuerySelectorAll("form,input,button,textarea"));
        Assert.Contains(result.Report.Diagnostics, item => item.Code == "word-alt-chunk-active-content-removed");
    }

    [Fact]
    public void HtmlChunkNestedPastTheDepthLimitIsLeftOutWithADiagnostic() {
        static byte[] Nested(int levels) => System.Text.Encoding.UTF8.GetBytes(
            string.Concat(Enumerable.Repeat("<div>", levels)) + "Innermost" + string.Concat(Enumerable.Repeat("</div>", levels)));

        using WordDocument supported = CreateWithChunk(AlternativeFormatImportPartType.Html, Nested(900));
        Assert.Contains("Innermost", supported.ToHtml(), StringComparison.Ordinal);

        using WordDocument deeper = CreateWithChunk(AlternativeFormatImportPartType.Html, Nested(1100));
        var result = deeper.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());
        Assert.DoesNotContain("Innermost", result.RequireValue(), StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "word-alt-chunk-unreadable");
    }

    [Fact]
    public void ChunksShareOneInputLimitBeforeParsing() {
        byte[] bytes = System.Text.Encoding.UTF8.GetBytes("<p>Example</p>");
        using var document = CreateWithChunk(AlternativeFormatImportPartType.Html, bytes, 2);
        var options = new WordHtmlExportOptions { MaxTotalEmbeddedDocumentBytes = bytes.Length * 2 };

        Assert.Equal(2, new HtmlParser().ParseDocument(document.ToHtml(options)).QuerySelectorAll(".word-alt-chunk").Length);
        options.MaxTotalEmbeddedDocumentBytes--;
        var error = Assert.Throws<OfficeLimitExceededException>(() => document.ToHtml(options));
        Assert.Equal("word-embedded-document-size-limit-exceeded", error.Code);
    }

    [Fact]
    public void LocalLinksFollowEncodedIdsWithoutRewritingTheIdItself() {
        const string chunk = "<p id='g'>One</p><p id='url(#g)'>Two</p><a href='#url(%23g)'>Link</a>";
        using var document = CreateWithChunk(AlternativeFormatImportPartType.Html, System.Text.Encoding.UTF8.GetBytes(chunk));
        var wrapper = AssertChunkBetweenParagraphs(new HtmlParser().ParseDocument(document.ToHtml()));
        string target = wrapper.QuerySelectorAll("p")[1].Id!;
        Assert.EndsWith("-url(#g)", target, StringComparison.Ordinal);
        Assert.Equal("#" + target, Uri.UnescapeDataString(wrapper.QuerySelector("a")!.GetAttribute("href")!));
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
    public void RepeatedWordChunksShareTheDocumentElementLimit() {
        using var inner = WordDocument.Create();
        for (int i = 0; i < 50; i++) inner.AddParagraph("A");
        using var stream = new MemoryStream();
        inner.Save(stream);
        byte[] content = stream.ToArray();
        using var single = CreateWithChunk(AlternativeFormatImportPartType.WordprocessingML, content);
        using var repeated = CreateWithChunk(AlternativeFormatImportPartType.WordprocessingML, content, 20);
        var options = new WordHtmlExportOptions { MaxDocumentElements = 25000 };

        Assert.Contains("word-alt-chunk", single.ToHtml(options));
        var error = Assert.Throws<OfficeLimitExceededException>(() => repeated.ToHtml(options));
        Assert.Equal("word-element-limit-exceeded", error.Code);
    }

    [Fact]
    public void WordChunkLeavesDocumentHeadTagsToTheOuterPage() {
        using var inner = WordDocument.Create();
        inner.AddParagraph("Inside");
        using var saved = new MemoryStream();
        inner.Save(saved);
        using var document = CreateWithChunk(AlternativeFormatImportPartType.WordprocessingML, saved.ToArray());
        var options = new WordHtmlExportOptions { LossPolicy = OfficeLossPolicy.Fail };
        options.AdditionalMetaTags.Add(new WordHtmlMetaTag("reviewer", "team"));
        options.AdditionalLinkTags.Add(new WordHtmlLinkTag("stylesheet", "review.css"));
        var html = new HtmlParser().ParseDocument(document.ToHtml(options));
        Assert.Single(html.QuerySelectorAll("head meta[name=reviewer]"));
        Assert.Single(html.QuerySelectorAll("head link[href='review.css']"));
        Assert.Contains("Inside", AssertChunkBetweenParagraphs(html).TextContent, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<img src='data:image/png;base64,QUJD'>")]
    [InlineData("<div style='background-image:url(data:image/png;base64,QUJD)'>styled</div>")]
    [InlineData("<div style='background-image:url(d\\61ta:image/png;base64,QUJD)'>styled</div>")]
    [InlineData("<div style='background-image:image-set(\"data:image/png;base64,QUJD\" 1x)'>styled</div>")]
    [InlineData("<div style='background-image:-webkit-image-set(\"data:image/png;base64,QUJD\" 2x)'>styled</div>")]
    [InlineData("<div style='background-image:image-set(\"data:image/png;base64,QUJD\"/**/1x)'>styled</div>")]
    [InlineData("<div style='background-image:url(\"data:image/png;base64,QUJD\"/**/)'>styled</div>")]
    [InlineData("<div style='background-image:im\\61 ge-set(\"data:image/png;base64,QUJD\" 1x)'>styled</div>")]
    public void HtmlChunkCountsRetainedImageBytesAcrossCopies(string markup) {
        using var document = CreateWithChunk(AlternativeFormatImportPartType.Html, System.Text.Encoding.UTF8.GetBytes(markup), 2);
        var options = new WordHtmlExportOptions { MaxEmbeddedImageBytes = 3, MaxTotalEmbeddedImageBytes = 6 };
        Assert.Contains("QUJD", document.ToHtml(options), StringComparison.Ordinal);
        options.MaxEmbeddedImageBytes = 2;
        Assert.Equal("word-image-size-limit-exceeded", Assert.Throws<OfficeLimitExceededException>(() => document.ToHtml(options)).Code);
        options.MaxEmbeddedImageBytes = 3;
        options.MaxTotalEmbeddedImageBytes = 5;
        Assert.Equal("word-image-total-size-limit-exceeded", Assert.Throws<OfficeLimitExceededException>(() => document.ToHtml(options)).Code);
    }

    [Fact]
    public void WordChunkKeepsLocalListAndHeadingRulesWithoutRestylingThePage() {
        using var inner = WordDocument.Create();
        inner.AddParagraph("Chapter").Style = WordParagraphStyle.Heading1;
        inner.AddList(WordListStyle.HeadingIA1).AddItem("Intro");
        using var saved = new MemoryStream();
        inner.Save(saved);
        using var document = CreateWithChunk(AlternativeFormatImportPartType.WordprocessingML, saved.ToArray());
        var options = new WordHtmlExportOptions { IncludeListDefinitions = true, IncludeListStyles = false, IncludeParagraphClasses = true };
        var html = new HtmlParser().ParseDocument(document.ToHtml(options));
        var chunk = AssertChunkBetweenParagraphs(html);
        Assert.Contains("list-style-type:upper-roman", chunk.QuerySelector("ol")!.GetAttribute("style"), StringComparison.Ordinal);
        Assert.Contains("font-", chunk.QuerySelector("h1")!.GetAttribute("style"), StringComparison.Ordinal);
        Assert.Empty(chunk.QuerySelectorAll("style,link"));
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

    [Fact]
    public void HtmlChunkIsReadInTheCharacterSetItDeclares() {
        byte[] chunk = System.Text.Encoding.ASCII.GetBytes("<html><head><meta charset=\"windows-1252\"></head><body><p>Caf\u0001</p></body></html>");
        chunk[Array.IndexOf(chunk, (byte)1)] = 0xE9;
        using WordDocument document = CreateWithChunk(AlternativeFormatImportPartType.Html, chunk);

        IElement chunkElement = AssertChunkBetweenParagraphs(new HtmlParser().ParseDocument(document.ToHtml()));

        Assert.Equal("Caf\u00E9", Assert.Single(chunkElement.QuerySelectorAll("p")).TextContent);
    }

    [Fact]
    public void HtmlChunkKeepsTheLinkWithoutRequestingClickNotifications() {
        const string chunk = "<a href='https://example.com/page' ping='https://example.com/log'>Read</a>";
        using var document = CreateWithChunk(AlternativeFormatImportPartType.Html, System.Text.Encoding.UTF8.GetBytes(chunk));
        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());
        var wrapper = AssertChunkBetweenParagraphs(new HtmlParser().ParseDocument(result.RequireValue()));
        var link = Assert.Single(wrapper.QuerySelectorAll("a"));
        Assert.Equal("https://example.com/page", link.GetAttribute("href"));
        Assert.False(link.HasAttribute("ping"));
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "word-alt-chunk-active-content-removed");
    }

    [Fact]
    public void HtmlChunkRetainsFallbackTextWithoutHostComponentBindings() {
        const string chunk = "<office-card><p is='office-text'>Summary</p></office-card>";
        using var document = CreateWithChunk(AlternativeFormatImportPartType.Html, System.Text.Encoding.UTF8.GetBytes(chunk));
        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());
        IElement wrapper = AssertChunkBetweenParagraphs(new HtmlParser().ParseDocument(result.RequireValue()));

        Assert.Null(wrapper.QuerySelector("office-card, [is]"));
        Assert.Equal("Summary", Assert.Single(wrapper.QuerySelectorAll("p")).TextContent);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "word-alt-chunk-active-content-removed");
    }

    [Fact]
    public void HtmlChunkDropsStyleAndSvgValuesThatLoadDisallowedUrls() {
        const string chunk = "<p id=\"a\" style=\"background-image:url(file:///private/a.png)\">A</p><p id=\"b\" style=\"color:blue\">B</p>" +
            "<p style=\"background-image:image-set('file:///private/c.png' 1x)\">C</p>" +
            "<svg><rect id=\"r\" fill=\"url(file:///private/a.svg#g)\" stroke=\"url('https://example.com/p.svg#s')\"/></svg>";
        using WordDocument document = CreateWithChunk(AlternativeFormatImportPartType.Html, System.Text.Encoding.UTF8.GetBytes(chunk));
        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        IElement chunkElement = AssertChunkBetweenParagraphs(new HtmlParser().ParseDocument(result.RequireValue()));
        IElement[] paragraphs = chunkElement.QuerySelectorAll("p").ToArray();
        IElement rect = Assert.Single(chunkElement.QuerySelectorAll("rect"));

        Assert.Null(paragraphs[0].GetAttribute("style"));
        Assert.Equal("color:blue", paragraphs[1].GetAttribute("style"));
        Assert.Null(paragraphs[2].GetAttribute("style"));
        Assert.Null(rect.GetAttribute("fill"));
        Assert.Equal("url('https://example.com/p.svg#s')", rect.GetAttribute("stroke"));
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "word-alt-chunk-active-content-removed");
    }

    [Fact]
    public void LocalUrlReferencesFollowTheChunksScopedIds() {
        const string chunk = "<svg><defs><linearGradient id=\"g\"></linearGradient><filter id=\"f\"></filter></defs>" +
            "<rect fill=\"url(#g)\" style=\"filter:url('#f')\" stroke=\"url(#elsewhere)\"/></svg>";
        using WordDocument document = CreateWithChunk(AlternativeFormatImportPartType.Html, System.Text.Encoding.UTF8.GetBytes(chunk));

        IElement chunkElement = AssertChunkBetweenParagraphs(new HtmlParser().ParseDocument(document.ToHtml()));
        IElement rect = Assert.Single(chunkElement.QuerySelectorAll("rect"));
        string gradientId = Assert.Single(chunkElement.QuerySelectorAll("linearGradient")).GetAttribute("id")!;
        string filterId = Assert.Single(chunkElement.QuerySelectorAll("filter")).GetAttribute("id")!;

        Assert.NotEqual("g", gradientId);
        Assert.Equal("url(#" + gradientId + ")", rect.GetAttribute("fill"));
        Assert.Equal("filter:url('#" + filterId + "')", rect.GetAttribute("style"));
        Assert.Equal("url(#elsewhere)", rect.GetAttribute("stroke"));
    }

    [Fact]
    public void SvgPictureInAWordChunkIsIsolatedFromThePage() {
        byte[] inner = CreateWordWithSvg("<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 4 4\" onload=\"alert(1)\">" +
            "<script>alert(2)</script><a href=\"javascript:alert(3)\"><rect width=\"4\" height=\"4\" fill=\"red\" onclick=\"alert(4)\"/></a></svg>");
        using WordDocument document = CreateWithChunk(AlternativeFormatImportPartType.WordprocessingML, inner);
        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        IElement chunkElement = AssertChunkBetweenParagraphs(new HtmlParser().ParseDocument(result.RequireValue()));
        IElement image = Assert.Single(chunkElement.QuerySelectorAll("img"));
        Assert.StartsWith("data:image/svg+xml;base64,", image.GetAttribute("src"), StringComparison.Ordinal);
        Assert.Empty(chunkElement.QuerySelectorAll("svg,script,[onload],[onclick]"));
        Assert.DoesNotContain("alert(", result.RequireValue(), StringComparison.Ordinal);
    }

    [Fact]
    public void ImageSourceResolverOnlyReceivesImagesStoredInTheOuterDocument() {
        const string picture = "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 4 4\"><rect width=\"4\" height=\"4\"/></svg>";
        using var document = CreateWithChunk(AlternativeFormatImportPartType.WordprocessingML, CreateWordWithSvg(picture));
        using var stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(picture));
        document.AddParagraph().AddImage(stream, OfficeIMO.OfficeLength.Pixels(4), OfficeIMO.OfficeLength.Pixels(4), new WordImageOptions { FileName = "outer.svg" });
        int calls = 0;
        var options = new WordHtmlExportOptions { ImageSourceResolver = _ => { calls++; return "outer.svg"; } };
        var html = new HtmlParser().ParseDocument(document.ToHtml(options));
        Assert.Equal(1, calls);
        Assert.Single(html.QuerySelectorAll("img[src='outer.svg']"));
        Assert.Single(html.QuerySelectorAll("img[src^='data:image/']"));
    }

    [Fact]
    public void WordChunkImagesCountTowardThePagesAggregateImageLimit() {
        const string picture = "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 4 4\"><rect width=\"4\" height=\"4\"/></svg>";
        long pictureBytes = System.Text.Encoding.UTF8.GetByteCount(picture);
        using WordDocument document = CreateWithChunk(AlternativeFormatImportPartType.WordprocessingML, CreateWordWithSvg(picture));
        using (var stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(picture))) {
            document.AddParagraph().AddImage(stream, OfficeIMO.OfficeLength.Pixels(4), OfficeIMO.OfficeLength.Pixels(4), new WordImageOptions { FileName = "outer.svg" });
        }

        Assert.Equal(2, new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { MaxTotalEmbeddedImageBytes = pictureBytes * 2 }))
            .QuerySelectorAll("img").Length);
        var error = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
            document.ToHtml(new WordHtmlExportOptions { MaxTotalEmbeddedImageBytes = (pictureBytes * 2) - 1 }));
        Assert.Equal("word-image-total-size-limit-exceeded", error.Code);
    }

    // The output limit counts what a chunk writes once, and nothing for a chunk that is left out.
    [Theory]
    [InlineData("rtf")]
    [InlineData("text")]
    public void ChunksUseOnlyTheOutputCapacityTheyWrite(string format) {
        using WordDocument document = format == "rtf"
            ? CreateWithChunk(AlternativeFormatImportPartType.Rtf, System.Text.Encoding.ASCII.GetBytes(@"{\rtf1\ansi Rich text\par}"), count: 300)
            : CreateWithChunk(AlternativeFormatImportPartType.TextPlain, System.Text.Encoding.UTF8.GetBytes("x" + new string('\n', 300) + "y"));
        int length = document.ToHtml().Length;

        Assert.Equal(length, document.ToHtml(new WordHtmlExportOptions { MaxOutputCharacters = length }).Length);
    }

    private static byte[] CreateWordWithSvg(string svg) {
        using WordDocument innerDocument = WordDocument.Create();
        using (var picture = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(svg))) {
            innerDocument.AddParagraph().AddImage(picture, OfficeIMO.OfficeLength.Pixels(4), OfficeIMO.OfficeLength.Pixels(4), new WordImageOptions { FileName = "picture.svg" });
        }
        using var stream = new MemoryStream();
        innerDocument.Save(stream);
        return stream.ToArray();
    }

    // A document of "Before" and "After" with the chunk between them, written through the Open XML SDK
    // so the chunk's bytes are exactly what the test gives.
    private static WordDocument CreateWithChunk(PartTypeInfo partType, byte[] content, int count = 1) {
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
            for (int index = 0; index < count; index++) before.InsertAfterSelf(new AltChunk { Id = main.GetIdOfPart(part) });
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
