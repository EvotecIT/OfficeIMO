using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.Reader.Web;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Workflows.Tests;

public sealed class WebArticleEpubTests {
    [Fact]
    public async Task CapturesStaticProseMetadataNavigationAndLocalImagesInSourceOrder() {
        using var handler = new WebArticleEpubFixture();
        using var client = new HttpClient(handler);
        WebArticleEpubResult capture = await WebArticleEpubCapture.CaptureAsync(WebArticleEpubFixture.Sources(),
            new WebArticleEpubOptions { HttpClient = client, Web = new ReaderWebOptions { MaxResponseBytes = 2048 } });
        using var output = new MemoryStream();
        await capture.Publication.SaveAsync(output);
        output.Position = 0;
        EpubDocument book = EpubDocument.Load(output, new EpubLoadOptions { FallbackToHtmlScan = false });
        string[] titles = { "Harbour restoration", "Pruning the orchard", "Cartes côtières", "Station log" };
        Assert.Equal(titles, book.TableOfContents.Select(entry => entry.Label));
        Assert.Equal(titles, book.Chapters.Select(chapter => chapter.Title));
        Assert.Equal(book.Chapters.Select(chapter => chapter.Path), book.TableOfContents.Select(entry => entry.Target));
        Assert.Equal("en-GB", book.Language);
        Assert.Contains("original quarry", book.Chapters[0].Text);
        Assert.Contains("surviving stones", book.Chapters[0].Text);
        Assert.DoesNotContain("Sidebar", book.Chapters[0].Text);
        Assert.DoesNotContain("comments thread", book.Chapters[0].Text);
        Assert.DoesNotContain("Weather navigation", book.Chapters[0].Text);
        Assert.Contains("after the winter storms", book.Chapters[1].Text);
        Assert.Contains("The east orchard in its first spring", book.Chapters[1].Text);
        Assert.Contains("printemps", book.Chapters[2].Text);
        Assert.Contains("spring rainfall", book.Chapters[3].Text);
        Assert.DoesNotContain("Injected weather reading", book.Chapters[3].Text);

        Assert.Equal(new WebArticleMetadata("Harbour restoration", "Ada Rivera", "2026-03-08", "en-GB",
            new Uri(WebArticleEpubFixture.Origin + "/news/harbour"), "Harbour Gazette"), capture.Articles[0]);
        Assert.Equal(new WebArticleMetadata("Cartes côtières", "Camille Roy, Léa Martin", "2026-06-05T13:00:00Z", "fr-CA",
            new Uri(WebArticleEpubFixture.Origin + "/maps/reference"), "Revue maritime"), capture.Articles[2]);
        Assert.Equal(new Uri(WebArticleEpubFixture.Origin + "/journal/entry"), capture.Articles[1].CanonicalUrl);
        Assert.Equal(new WebArticleMetadata("Station log", "Mina Gray", "2026-09-10", "en-NZ",
            new Uri(WebArticleEpubFixture.Origin + "/station"), "Station Notes"), capture.Articles[3]);

        output.Position = 0;
        using var zip = new ZipArchive(output, ZipArchiveMode.Read, leaveOpen: true);
        XNamespace html = "http://www.w3.org/1999/xhtml";
        XDocument news = ReadChapter(0);
        Assert.Contains(news.Descendants(html + "a"), link =>
            (string?)link.Attribute("href") == WebArticleEpubFixture.Origin + "/news/harbour" && link.Value == "Harbour Gazette");
        string newsAnchor = AssertInternalLink(news, "See the repair note", "Work on the eastern pier");
        XDocument blog = ReadChapter(1);
        Assert.Empty(blog.Descendants(html + "blog-prose"));
        XElement[] embeddedImages = blog.Descendants(html + "img").ToArray();
        Assert.Equal(new[] { "Young apple tree", "Apple tree fallback" }, embeddedImages.Select(image => (string?)image.Attribute("alt")));
        Assert.Equal("#" + (string?)embeddedImages[1].Attribute("id"),
            (string?)Assert.Single(blog.Descendants(html + "a"), link => link.Value == "See the orchard photo").Attribute("href"));
        string src = Assert.Single(embeddedImages.Select(image => (string?)image.Attribute("src")).Distinct())!;
        var imageUri = new Uri(new Uri("epub://book/" + book.Chapters[1].Path), src);
        Assert.Equal("epub", imageUri.Scheme);
        using var bitmap = new MemoryStream();
        using (Stream imageStream = zip.GetEntry(imageUri.AbsolutePath.TrimStart('/'))!.Open()) imageStream.CopyTo(bitmap);
        Assert.Equal(WebArticleEpubFixture.Tree, bitmap.ToArray());
        var schema = ReadChapter(2);
        Assert.Contains(schema.Descendants(html + "article"), element => (string?)element.Attribute("lang") == "fr-CA");
        Assert.Contains("Camille Roy, Léa Martin", schema.Root!.Value);
        Assert.Contains("2026-06-05T13:00:00Z", schema.Root.Value);
        XDocument station = ReadChapter(3);
        Assert.Empty(station.Descendants(html + "script"));
        Assert.Empty(station.Descendants().Attributes("onclick"));
        Assert.NotEqual(newsAnchor, AssertInternalLink(station, "Read the update", "The observer checked the rain gauge"));

        var skipped = capture.Report.Diagnostics.Where(diagnostic => diagnostic.Code == "WEB_EPUB_RESOURCE_SKIPPED").ToArray();
        Assert.Equal(new[] { "/journal/images/unavailable.webp", "/tagged.png", "/analytics/tracking-pixel.gif",
                "/spacer.png", "/unavailable.png", "/over-budget.png", "/blocked.png" },
            skipped.Select(item => new Uri(item.Location!).PathAndQuery));
        Assert.Equal(OfficeConversionLossKind.None, skipped[0].LossKind);
        Assert.All(skipped.Skip(1), item => Assert.Equal(OfficeConversionLossKind.Omission, item.LossKind));
        Assert.Equal(new[] { "/news/harbour", "/blog", "/journal/entry", "/journal/images/tree.png",
            "/journal/images/unavailable.webp", "/spacer.png", "/unavailable.png", "/over-budget.png", "/blocked.png" }, handler.Requests);

        string AssertInternalLink(XDocument chapter, string label, string targetText) {
            XElement link = Assert.Single(chapter.Descendants(html + "a"), element => element.Value == label);
            string href = (string)link.Attribute("href")!;
            Assert.StartsWith("#", href);
            XElement target = Assert.Single(chapter.Descendants(), element => (string?)element.Attribute("id") == href.Substring(1));
            Assert.Contains(targetText, target.Value);
            return href;
        }

        XDocument ReadChapter(int index) {
            using Stream chapter = zip.GetEntry(book.Chapters[index].Path)!.Open();
            return XDocument.Load(chapter);
        }
    }

    [Fact]
    public async Task CapturedChapterKeepsListNumberingAndNearestTextDirection() {
        const string html = """
            <html dir="ltr"><body dir=" RTL "><article>
            <h1>قواعد السباق</h1><p>تشمل قواعد السباق التعليمات التالية لجميع المتسابقين.</p>
            <ol start=" 5 items" reversed><li>First instruction</li><li value="-2 reset">An explicit number</li></ol>
            <ol start="five"><li value="two">Invalid numbering falls back to default</li></ol>
            <p dir="LTR">The official name is Coast Run.</p>
            </article></body></html>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        result.Report.ThrowIfLoss();
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        XElement article = Assert.Single(chapter.Descendants(xhtml + "article"));
        Assert.Equal("rtl", (string?)article.Attribute("dir"));
        Assert.Equal("ltr", (string?)article.Elements(xhtml + "p").Single(p => p.Value.Contains("Coast Run")).Attribute("dir"));
        XElement[] lists = article.Elements(xhtml + "ol").ToArray();
        Assert.Equal("5", (string?)lists[0].Attribute("start"));
        Assert.NotNull(lists[0].Attribute("reversed"));
        Assert.Equal("-2", (string?)lists[0].Elements(xhtml + "li").Last().Attribute("value"));
        Assert.Null(lists[1].Attribute("start"));
        Assert.Null(lists[1].Element(xhtml + "li")!.Attribute("value"));
    }

    [Theory]
    [InlineData("<span id='intro'>Field notes</span>")]
    [InlineData("<a name='intro'>Field notes</a>")]
    public async Task CapturedHeadingKeepsDescendantFragmentDestinations(string title) {
        string html = "<article><h1>" + title + "</h1><p>Read the field observations from the north ridge.</p>" +
            "<p><a href='#intro'>Back to introduction</a></p></article>";
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        XElement link = Assert.Single(chapter.Descendants(xhtml + "a"), link => link.Value == "Back to introduction");
        string href = (string)link.Attribute("href")!;
        Assert.StartsWith("#", href);
        XElement destination = Assert.Single(chapter.Descendants(), element => (string?)element.Attribute("id") == href.Substring(1));
        Assert.Equal("Field notes", destination.Value);
        Assert.Equal("Field notes", Assert.Single(chapter.Descendants(xhtml + "h1")).Value);
    }

    [Fact]
    public async Task CapturedLinksKeepLegacyAliasesAndPreferElementIds() {
        const string html = """
            <article><h1>Field notes</h1><p>The field observations describe the north ridge.</p>
            <p><a id="note" name="legacy-note">Field observation</a></p>
            <p><a name="station">Legacy station note</a></p>
            <p id="station">Actual station note</p>
            <p><a href="#note">Modern link</a> <a href="#legacy-note">Legacy link</a>
            <a href="#station">Station link</a></p></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        var links = chapter.Descendants(xhtml + "a").Where(link => link.Attribute("href") != null).ToDictionary(link => link.Value);
        XElement note = Assert.Single(chapter.Descendants(xhtml + "a"), anchor => anchor.Value == "Field observation");
        XElement station = Assert.Single(chapter.Descendants(xhtml + "p"), anchor => anchor.Value == "Actual station note");
        Assert.NotNull(note.Attribute("id"));
        Assert.NotNull(station.Attribute("id"));
        Assert.Equal("#" + (string?)note.Attribute("id"), (string?)links["Modern link"].Attribute("href"));
        Assert.Equal("#" + (string?)note.Attribute("id"), (string?)links["Legacy link"].Attribute("href"));
        Assert.Equal("#" + (string?)station.Attribute("id"), (string?)links["Station link"].Attribute("href"));
    }

    [Fact]
    public async Task RemapsFragmentsOnlyWhenTheyResolveToTheCapturedArticle() {
        const string html = """
            <base href="/manual/">
            <article><h1>Field notes</h1><p id="note">The field observations describe the north ridge.</p>
            <p><a href="#note">Manual note</a> <a href="#appendix">Manual appendix</a>
            <a href="/field-notes#note">Article note</a></p></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        var links = chapter.Descendants(xhtml + "a").ToDictionary(link => link.Value);
        XElement note = Assert.Single(chapter.Descendants(xhtml + "p"), p => p.Value.StartsWith("The field observations", StringComparison.Ordinal));
        string id = Assert.IsType<XAttribute>(note.Attribute("id")).Value;
        Assert.Equal(WebArticleEpubFixture.Origin + "/manual/#note", (string?)links["Manual note"].Attribute("href"));
        Assert.Equal(WebArticleEpubFixture.Origin + "/manual/#appendix", (string?)links["Manual appendix"].Attribute("href"));
        Assert.Equal("#" + id, (string?)links["Article note"].Attribute("href"));
    }

    [Theory]
    [InlineData(1200, "/landing", false)]
    [InlineData(8200, "/landing", false)]
    [InlineData(8200, "file:///unavailable", true)]
    public async Task ValidatesFullStructuredCanonicalCandidatesInOrder(int pathLength, string mainEntity, bool useId) {
        string url = WebArticleEpubFixture.Origin + "/" + new string('a', pathLength);
        string html = $$"""
            <script type="application/ld+json">
            {"@type":"Article","url":"{{url}}","mainEntityOfPage":{"@id":"{{mainEntity}}"},"@id":"/reference"}
            </script>
            <article><p>The field team published its observations from the ridge.</p></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        string expected = useId ? WebArticleEpubFixture.Origin + "/reference" :
            pathLength == 1200 ? url : WebArticleEpubFixture.Origin + "/landing";
        Assert.Equal(expected, Assert.Single(result.Articles).CanonicalUrl.AbsoluteUri);
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        Assert.Equal(expected, (string?)Assert.Single(chapter.Descendants(xhtml + "a")).Attribute("href"));
    }

    [Theory]
    [InlineData(2, true)]
    [InlineData(4, false)]
    public async Task AppliesASeparateNodeBudgetToTheCombinedManuscript(int articleCount, bool fits) {
        const int paragraphs = 26_000;
        string html = "<article>" + string.Concat(Enumerable.Repeat("<p>Notes from the ridge.</p>", paragraphs)) + "</article>";
        var sources = Enumerable.Range(1, articleCount).Select(index => ArticleSnapshot(html, "/field-notes/" + index)).ToArray();
        if (!fits) {
            var error = await Assert.ThrowsAsync<OfficeLimitExceededException>(() => WebArticleEpubCapture.CaptureAsync(sources));
            Assert.Equal(nameof(HtmlConversionLimits.MaxHtmlNodes), error.LimitName);
            Assert.Equal(200_000L, error.Limit);
            return;
        }
        var result = await WebArticleEpubCapture.CaptureAsync(sources);
        using EpubPublication publication = result.Publication;
        Assert.Equal(articleCount, publication.Spine.Count);
        foreach (EpubSpineItem item in publication.Spine) {
            XDocument chapter = publication.GetContentXml(item.ManifestId);
            XNamespace xhtml = chapter.Root!.Name.Namespace;
            Assert.Equal(paragraphs, Assert.Single(chapter.Descendants(xhtml + "article"))
                .Elements(xhtml + "p").Count(p => p.Value == "Notes from the ridge."));
        }
    }

    private static WebArticleSource ArticleSnapshot(string html, string path = "/field-notes") =>
        new WebArticleSource(new Uri(WebArticleEpubFixture.Origin + path), html);

    [Fact]
    public async Task KeepsImageNamesForEmbeddedImagesAndSkippedImages() {
        const string html = """
            <p id="sheet" hidden>Survey sheet</p>
            <article><p>The field team published photographs from the ridge survey.</p>
            <img src="/journal/images/tree.png" alt="Apple tree">
            <img src="/journal/images/tree.png" aria-label="Ridge orchard">
            <img src="/journal/images/tree.png" aria-labelledby="sheet">
            <figure><img src="/journal/images/tree.png"><figcaption>Orchard in spring</figcaption></figure>
            <figure><img src="/journal/images/tree.png" alt=""><figcaption>Decorative illustration</figcaption></figure>
            <img src="/unavailable.png" title="Map of the east orchard">
            </article>
            """;
        using var client = new HttpClient(new WebArticleEpubFixture());
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) },
            new WebArticleEpubOptions { HttpClient = client });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        Assert.Equal(new[] { "Apple tree", "Ridge orchard", "Survey sheet", "Orchard in spring", "" },
            chapter.Descendants(xhtml + "img").Select(image => (string?)image.Attribute("alt")));
        Assert.Contains("Map of the east orchard", chapter.Root.Value);
        Assert.Contains(result.Report.Diagnostics, item => item.Location == WebArticleEpubFixture.Origin + "/unavailable.png" &&
            item.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public async Task UndescribedImagesAreReportedAndExplicitDecorationIsRetained() {
        const string html = """
            <article><p>The field team published photographs from the ridge survey.</p>
            <img src="/journal/images/tree.png?campaign=morning">
            <img src="/journal/images/tree.png" role="presentation">
            <img src="/journal/images/tree.png" alt=""></article>
            """;
        using var handler = new WebArticleEpubFixture();
        using var client = new HttpClient(handler);
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) },
            new WebArticleEpubOptions { HttpClient = client });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        Assert.Equal(new[] { "", "" }, chapter.Descendants(xhtml + "img").Select(image => (string?)image.Attribute("alt")));
        var skipped = Assert.Single(result.Report.Diagnostics, item => item.Code == "WEB_EPUB_RESOURCE_SKIPPED");
        Assert.Equal(WebArticleEpubFixture.Origin + "/journal/images/tree.png", skipped.Location);
        Assert.Contains("description", skipped.Message);
        Assert.Equal(OfficeConversionLossKind.Omission, skipped.LossKind);
        Assert.Single(handler.Requests);
        Assert.Throws<OfficeConversionException>(() => result.Report.ThrowIfLoss());
    }

    [Fact]
    public async Task RejectsExcessiveAggregateExpansionOfImageNames() {
        string html = "<span id='map-label' hidden>" + new string('a', 1024) + "</span>" +
            "<article><p>The field team published photographs from the ridge survey.</p>" +
            string.Concat(Enumerable.Repeat("<img aria-labelledby='map-label'>", 2050)) + "</article>";
        var exception = await Assert.ThrowsAsync<InvalidDataException>(() =>
            WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) }));
        Assert.Contains("Expanded image names exceed", exception.Message);
    }

    [Fact]
    public async Task KeepsContactLinksAndDropsDisallowedHyperlinkSchemes() {
        const string html = """
            <article><p>Contact the field team about the ridge survey.</p>
            <p><a href="mailto:field@example.org">Email the team</a>
            <a href="tel:+12025550144">Call the team</a>
            <a href="javascript:alert(1)">Unsafe link</a>
            <a href="file:///private.txt">Local file</a></p></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        var links = chapter.Descendants(xhtml + "a").ToDictionary(link => link.Value);
        Assert.Equal("mailto:field@example.org", (string?)links["Email the team"].Attribute("href"));
        Assert.Equal("tel:+12025550144", (string?)links["Call the team"].Attribute("href"));
        Assert.Null(links["Unsafe link"].Attribute("href"));
        Assert.Null(links["Local file"].Attribute("href"));
    }

    [Fact]
    public async Task OmittedMathMlReportsLossAndKeepsOnlyTheAuthoredDescription() {
        const string html = """
            <article><p>The reliability exercise uses the following ratios.</p>
            <p><math alttext="One half"><mfrac><mn>1</mn><mn>2</mn></mfrac></math></p>
            <p><math><mfrac><mn>3</mn><mn>4</mn></mfrac></math></p></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        string text = chapter.Root!.Value;
        Assert.Contains("One half", text);
        Assert.DoesNotContain("12", text);
        Assert.DoesNotContain("34", text);
        Assert.Equal(2, result.Report.Diagnostics.Count(item => item.Message.Contains("MathML") &&
            item.Location == WebArticleEpubFixture.Origin + "/field-notes" && item.LossKind == OfficeConversionLossKind.Omission));
        Assert.Throws<OfficeConversionException>(() => result.Report.ThrowIfLoss());
    }

    [Fact]
    public async Task ArticleTableKeepsZeroRowspanForTheRestOfItsRowGroup() {
        const string html = """
            <article><p>The survey report groups observations by station.</p>
            <table><tbody><tr><th rowspan=" 0">North station</th><td colspan=" 0">Rainfall</td></tr>
            <tr><td>Wind direction</td></tr></tbody>
            <tbody><tr><td rowspan=" +2 ">South station</td><td>Temperature</td></tr>
            <tr><td>Humidity</td></tr></tbody></table></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        Assert.Equal("0", (string?)Assert.Single(chapter.Descendants(xhtml + "th")).Attribute("rowspan"));
        XElement[] cells = chapter.Descendants(xhtml + "td").ToArray();
        Assert.Null(cells.Single(cell => cell.Value == "Rainfall").Attribute("colspan"));
        Assert.Equal("2", (string?)cells.Single(cell => cell.Value == "South station").Attribute("rowspan"));
    }

    [Fact]
    public async Task ArticleTableKeepsScopedAndExplicitHeaderAssociations() {
        const string html = """
            <article><p>The survey groups recorded rainfall by station and quarter.</p>
            <table><colgroup><col></colgroup><colgroup span=" +2 columns"></colgroup>
            <thead><tr><th>Station</th><th id="quarter" scope="COLGROUP" colspan="2">First quarter</th></tr></thead>
            <tbody><tr><th id="station" scope="row">North station</th>
            <td headers="quarter station missing outside may">April rainfall</td>
            <td id="may">May rainfall</td></tr></tbody></table>
            <table><tbody><tr><th id="outside" scope="invalid">Other table</th></tr></tbody></table>
            </article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        result.Report.ThrowIfLoss();
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        var headers = chapter.Descendants(xhtml + "th").ToDictionary(cell => cell.Value);
        Assert.Equal("colgroup", (string?)headers["First quarter"].Attribute("scope"));
        Assert.Equal("row", (string?)headers["North station"].Attribute("scope"));
        Assert.Null(headers["Other table"].Attribute("scope"));
        Assert.Equal("2", (string?)chapter.Descendants(xhtml + "colgroup").Last().Attribute("span"));
        string groupId = (string)headers["First quarter"].Attribute("id")!;
        string stationId = (string)headers["North station"].Attribute("id")!;
        Assert.NotEqual("quarter", groupId);
        Assert.NotEqual("station", stationId);
        XElement april = Assert.Single(chapter.Descendants(xhtml + "td"), cell => cell.Value == "April rainfall");
        Assert.Equal(groupId + " " + stationId, (string?)april.Attribute("headers"));
    }

    [Fact]
    public async Task SelectedOrderedListKeepsItsContainerAndNumbering() {
        const string html = """
            <ol itemprop="articleBody" start="5" reversed>
            <li>Collect the original samples.</li><li value="2">Record the final observations.</li></ol>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        XElement list = Assert.Single(chapter.Descendants(xhtml + "ol"));
        Assert.Equal("5", (string?)list.Attribute("start"));
        Assert.NotNull(list.Attribute("reversed"));
        Assert.Equal("2", (string?)list.Elements(xhtml + "li").Last().Attribute("value"));
    }

    [Fact]
    public async Task MatchingTitleHeadingKeepsItsOwnLanguageAndDirection() {
        const string html = """
            <article lang="ar" dir="rtl"><h1 lang="en" dir="ltr">Station notes</h1>
            <p>يتضمن التقرير سجل الأحوال الجوية للمحطة الجبلية.</p></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        XElement heading = Assert.Single(chapter.Descendants(xhtml + "h1"));
        Assert.Equal("Station notes", heading.Value);
        Assert.Equal("ltr", (string?)heading.Attribute("dir"));
        Assert.Equal("en", (string?)heading.Attribute("lang"));
    }

    [Fact]
    public async Task MatchingTitleHeadingKeepsInlineContent() {
        const string html = """
            <article><h1>Area in m<sup>2</sup> at <a href="/stations/north">North Station</a></h1>
            <p>The land survey reports the area of each plot in square metres.</p></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        XElement heading = Assert.Single(chapter.Descendants(xhtml + "h1"));
        Assert.Equal("2", heading.Element(xhtml + "sup")?.Value);
        XElement link = Assert.Single(heading.Elements(xhtml + "a"));
        Assert.Equal("North Station", link.Value);
        Assert.Equal(WebArticleEpubFixture.Origin + "/stations/north", (string?)link.Attribute("href"));
    }

    [Fact]
    public async Task CapturedTitleRemainsVisibleAfterItsControlIsRemoved() {
        const string html = """
            <article><h1><button type="button">Maintenance checklist</button></h1>
            <p>The crew recorded progress after the morning shift.</p></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        Assert.Equal("Maintenance checklist", Assert.Single(chapter.Descendants(xhtml + "h1")).Value);
        Assert.Empty(chapter.Descendants(xhtml + "button"));
    }

    [Fact]
    public async Task ArticleTaskListsKeepReadOnlyCheckboxStates() {
        const string html = """
            <article><h1>Maintenance checklist</h1><p>The crew recorded progress after the morning shift.</p>
            <ul><li><input type="CHECKBOX" disabled checked onfocus="alert(1)">Check the gates</li>
            <li><input type="checkbox" disabled>Record the water level</li>
            <li><input type="checkbox" checked>Confirm tomorrow's shift</li></ul></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        XElement list = Assert.Single(chapter.Descendants(xhtml + "ul"));
        Assert.Equal(new[] { "[x] Check the gates", "[ ] Record the water level", "Confirm tomorrow's shift" },
            list.Elements(xhtml + "li").Select(item => item.Value));
        Assert.Empty(list.Descendants(xhtml + "input"));
        Assert.Empty(list.Descendants().Attributes("onfocus"));
    }

    [Fact]
    public async Task ArticleCheckboxesFollowDisabledFieldsetAndLegendRules() {
        const string html = """
            <article><h1>Maintenance checklist</h1><p>The crew recorded progress after the morning shift.</p>
            <fieldset disabled><legend><input type="checkbox" checked>Confirm tomorrow's shift</legend>
            <ul><li><input type="checkbox" checked>Check the gates</li>
            <li><input type="checkbox">Record the water level</li></ul></fieldset></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        XElement list = Assert.Single(chapter.Descendants(xhtml + "ul"));
        Assert.Equal(new[] { "[x] Check the gates", "[ ] Record the water level" },
            list.Elements(xhtml + "li").Select(item => item.Value));
        Assert.Contains("Confirm tomorrow's shift", chapter.Root.Value);
        Assert.DoesNotContain("[x] Confirm tomorrow's shift", chapter.Root.Value);
    }

    [Fact]
    public async Task ArticleTaskListKeepsAccessibleNamesWhenThereIsNoVisibleLabel() {
        const string html = """
            <article><h1>Maintenance checklist</h1><p>The crew recorded progress after the morning shift.</p>
            <span id="task" hidden>Check the gates</span><ul>
            <li><input type="checkbox" disabled checked aria-labelledby="task"></li>
            <li><input type="checkbox" disabled aria-label="Log the water level"></li>
            <li><input type="checkbox" disabled aria-label="Number the stones">Number the stones</li></ul></article>
            """;
        var result = await WebArticleEpubCapture.CaptureAsync(new[] { ArticleSnapshot(html) });
        using EpubPublication publication = result.Publication;
        XDocument chapter = publication.GetContentXml(publication.Spine.Single().ManifestId);
        XNamespace xhtml = chapter.Root!.Name.Namespace;
        XElement list = Assert.Single(chapter.Descendants(xhtml + "ul"));
        Assert.Equal(new[] { "[x] Check the gates", "[ ] Log the water level", "[ ] Number the stones" },
            list.Elements(xhtml + "li").Select(item => item.Value));
    }

    [Fact]
    public async Task RejectsAnArticleResponseAboveTheReaderWebLimit() {
        using var client = new HttpClient(new WebArticleEpubFixture());
        OfficeIMO.OfficeLimitExceededException error = await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => WebArticleEpubCapture.CaptureAsync(
            new[] { new WebArticleSource(new Uri(WebArticleEpubFixture.Origin + "/large")) },
            new WebArticleEpubOptions { HttpClient = client, Web = new ReaderWebOptions { MaxResponseBytes = 2048 } }));
        Assert.Contains("web input byte limit", error.Message);
    }

    [Fact]
    public async Task SkipsCrossOriginImagesWhenTheCallerClientSendsDefaultCredentials() {
        using var handler = new WebArticleEpubFixture();
        using var client = new HttpClient(handler);
        client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", "fixture-token");
        const string html = """
            <base href="https://images.example/assets/">
            <article><h1>Field notes</h1><p>The field notes describe habitats along the ridge.</p>
            <img src="ridge.png" alt="The ridge"></article>
            """;
        WebArticleEpubResult capture = await WebArticleEpubCapture.CaptureAsync(
            new[] { new WebArticleSource(new Uri(WebArticleEpubFixture.Origin + "/notes"), html) },
            new WebArticleEpubOptions { HttpClient = client });
        Assert.Empty(handler.Requests);
        Assert.Contains(capture.Report.Diagnostics, item => item.Code == "WEB_EPUB_RESOURCE_SKIPPED" &&
            item.Location == "https://images.example/assets/ridge.png" && item.Message.Contains("default credentials"));
    }

    [Fact]
    public async Task RejectsExcessiveAggregateExpansionOfRelativeReferences() {
        string html = "<base href='https://articles.example/" + new string('a', 4096) + "/'>" +
            "<article><p>The county published revised walking routes after surveying the ridge.</p>" +
            string.Concat(Enumerable.Repeat("<a href='map'>Trail map</a> ", 550)) + "</article>";
        var error = await Assert.ThrowsAsync<InvalidDataException>(() => WebArticleEpubCapture.CaptureAsync(
            new[] { new WebArticleSource(new Uri(WebArticleEpubFixture.Origin + "/notes"), html) }));
        Assert.Contains("Resolved article references exceed", error.Message);
    }

    [Fact]
    public async Task FailedChunkedImagesCountAgainstTheCollectionDownloadBudget() {
        using var handler = new OversizedImageHandler();
        using var client = new HttpClient(handler);
        string html = "<article><p>Ten landscape photographs illustrate the field survey.</p>" +
            string.Concat(Enumerable.Range(0, 10).Select(index => $"<img src='/landscape-{index}.png' alt=''>")) + "</article>";
        var result = await WebArticleEpubCapture.CaptureAsync(
            new[] { new WebArticleSource(new Uri(WebArticleEpubFixture.Origin + "/survey"), html) },
            new WebArticleEpubOptions { HttpClient = client });
        Assert.Equal(7, handler.Requests);
        Assert.Equal(32L * 1024 * 1024, handler.BytesRead);
        Assert.Contains(result.Report.Diagnostics, item => item.Location!.EndsWith("/landscape-7.png", StringComparison.Ordinal) &&
            item.Message.Contains("image budget"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RegisteredUrlListRoutePublishesOrRejectsReportedImageLoss(bool failOnLoss) {
        using var client = new HttpClient(new WebArticleEpubFixture());
        string root = Path.Combine(Path.GetTempPath(), "officeimo-web-epub-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string source = Path.Combine(root, "reading.webarticles");
            string output = Path.Combine(root, "reading.epub");
            File.WriteAllText(source, WebArticleEpubFixture.Origin + "/blog\n\n" + WebArticleEpubFixture.Origin + "/news/harbour\n",
                new UTF8Encoding(true, true));
            OfficeWorkflow.RegisterConversions();
            var options = new OfficeConversionOptions {
                LossPolicy = failOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report,
                RouteOptions = new OfficeWorkflowRouteOptions {
                    EpubManuscript = new EpubManuscriptOptions { RetentionLimits = new EpubPublicationLoadOptions { MaxEntries = 1 } },
                    WebArticleEpub = new WebArticleEpubOptions {
                        HttpClient = client, Title = "Weekend reading", Web = new ReaderWebOptions { MaxResponseBytes = 2048 }
                    }
                }
            };
            if (failOnLoss) {
                var error = await Assert.ThrowsAsync<OfficeConversionException>(() => OfficeConverter.ConvertAsync(source, output, options));
                Assert.Contains(error.Report.Diagnostics, item => item.Code == "WEB_EPUB_RESOURCE_SKIPPED");
                Assert.False(File.Exists(output));
            } else {
                OfficeWorkflowResult report = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
                    Operation = OfficeWorkflowOperation.Convert, InputPath = source, OutputPath = output,
                    ConversionRouteId = "web-articles-epub", ConversionOptions = options
                });
                Assert.Equal(output, report.OutputPath);
                Assert.Contains(report.Diagnostics, item => item.Code == "WEB_EPUB_RESOURCE_SKIPPED");
                EpubDocument book = EpubDocument.Load(output);
                Assert.Equal("Weekend reading", book.Title);
                Assert.Equal(new[] { "Pruning the orchard", "Harbour restoration" }, book.Chapters.Select(chapter => chapter.Title));
            }
        } finally {
            Directory.Delete(root, true);
        }
    }

    private sealed class OversizedImageHandler : HttpMessageHandler {
        private readonly byte[] payload = new byte[5 * 1024 * 1024 + 128];
        internal int Requests { get; private set; }
        internal long BytesRead { get; private set; }

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) {
            Requests++;
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) {
                RequestMessage = request,
                Content = new StreamContent(new ChunkedImage(this))
            });
        }

        private sealed class ChunkedImage(OversizedImageHandler handler) : MemoryStream(handler.payload, writable: false) {
            public override bool CanSeek => false;

            public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = Read(buffer, offset, count);
                handler.BytesRead += read;
                return Task.FromResult(read);
            }
        }
    }
}
