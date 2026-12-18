using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Epub;

namespace OfficeIMO.Mobi.Tests;

public sealed class MobiWriterTests {
    [Fact]
    public void ReopensCompressedStandaloneBookWithCrossChapterLinksAndEmbeddedResources() {
        var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Le canal oublié", Language = "fr" });
        book.AddCreator("author1", new EpubContributorMetadata { Name = "Ada Reader" });
        book.AddCreator("author2", new EpubContributorMetadata { Name = "Jo Chen" });
        byte[] cover = new OfficeRasterImage(200, 300).ToBytes(OfficeImageExportFormat.Png);
        book.AddResource("cover", "EPUB/figures/cover.png", "image/png", cover);
        book.CoverImage("cover");
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "OfficeIMOBaselineSans-Regular.ttf"));
        book.AddResource("font", "EPUB/fonts/reading.ttf", "font/ttf", font);
        book.AddStylesheet("reading", "EPUB/css/reading.css",
            "@font-face{font-family:Reading;src:url('../fonts/reading.ttf')}p{font-family:Reading;color:#123456}");
        string longText = string.Concat(Enumerable.Repeat("Écluse navigable 山🙂. ", 400));
        book.AddChapter("one", "EPUB/one.xhtml", "Entrée",
            "<h1 id='start'>Canal</h1><h2 id='links'>Liens</h2><p><a href='two%2520canal.xhtml#écluse'>Traversez</a></p><h2 id='route'>Trajet</h2><p>" + longText + "</p>", new[] { "reading" });
        book.AddChapter("two", "EPUB/two%20canal.xhtml", "Sortie",
            "<p>Déjà passé 🙂.</p><h2 id='écluse'>Dernière écluse</h2><p><img src='figures/cover.png' alt='Canal' /></p><h3 id='arrivee'>Arrivée</h3>");
        book.Navigation(new[] {
            new EpubNavigationEntry("Entrée", "EPUB/one.xhtml#start", new[] {
                new EpubNavigationEntry("Liens", "EPUB/one.xhtml#links"),
                new EpubNavigationEntry("Trajet", "EPUB/one.xhtml#route")
            }),
            new EpubNavigationEntry("Dernière écluse", "EPUB/two%2520canal.xhtml#%C3%A9cluse",
                new[] { new EpubNavigationEntry("Arrivée", "EPUB/two%2520canal.xhtml#arrivee") })
        });
        using var source = new MemoryStream();
        book.Save(source);
        source.Position = 0;
        using var azw3 = new MemoryStream();
        OfficeConversionReport report = MobiWriter.WriteAzw3(source, azw3, MobiDocument.MaxInputBytes);
        Assert.False(report.HasLoss, string.Join("\n", report.Diagnostics.Select(d => d.Code + ": " + d.Message)));
        Assert.Equal(2, report.ItemsWritten);

        byte[] binary = azw3.ToArray();
        int header = Read32(binary, 78);
        Assert.Equal("BOOKMOBI", Encoding.ASCII.GetString(binary, 60, 8));
        Assert.Equal(2, Read16(binary, header));
        Assert.Equal(0, Read16(binary, header + 12));
        Assert.True(Read16(binary, header + 8) > 1);
        Assert.Equal(8, Read32(binary, header + 36));
        Assert.True(Read32(binary, header + 196) > 1);
        var exth = ReadExth(binary, header);
        Assert.Equal("PDOC", Encoding.ASCII.GetString(exth[501]));
        Assert.DoesNotContain(new[] { 113, 121, 504 }, exth.ContainsKey);
        int firstResource = Read32(binary, header + 108);
        int thumbnail = Read32(binary, 78 + 8 * (firstResource + Read32(exth[202], 0)));
        Assert.Equal(0xffd8, Read16(binary, thumbnail));
        int fontRecord = Assert.Single(Enumerable.Range(firstResource, Read32(exth[125], 0))
            .Select(record => Read32(binary, 78 + record * 8)),
            offset => Encoding.ASCII.GetString(binary, offset, 4) == "FONT");
        int fontData = fontRecord + Read32(binary, fontRecord + 12);
        Assert.Equal(font, binary.AsSpan(fontData, font.Length).ToArray());

        azw3.Position = 0;
        var reopened = EpubImport.Import(azw3, "canal.azw3");
        using var epub = new MemoryStream();
        reopened.Value.Save(epub);
        epub.Position = 0;
        EpubDocument imported = EpubDocument.Load(epub, new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
        Assert.Equal("Le canal oublié", imported.Title);
        Assert.Equal("fr", imported.Language);
        Assert.Equal(new[] { "Ada Reader", "Jo Chen" }, imported.Metadata.Where(item => item.Name == "creator").Select(item => item.Value));
        Assert.Contains(longText.Trim(), imported.Chapters[0].Text);
        Assert.Equal(new[] { "Entrée", "Dernière écluse" }, imported.TableOfContents.Select(item => item.Label));
        Assert.Equal(new[] { "Liens", "Trajet" }, imported.TableOfContents[0].Children.Select(item => item.Label));
        var target = imported.TableOfContents[1];
        Assert.Equal("Arrivée", Assert.Single(target.Children).Label);
        XNamespace html = "http://www.w3.org/1999/xhtml";
        var first = XDocument.Parse(imported.Chapters[0].Html!);
        XElement link = Assert.Single(first.Descendants(html + "a"));
        var linkTarget = EpubReference.Resolve(imported.Chapters[0].Path, null, (string)link.Attribute("href")!);
        Assert.Equal(target.Target, linkTarget.ContainerPath);
        Assert.Equal(target.Fragment, linkTarget.Fragment);
        var second = XDocument.Parse(imported.Chapters[1].Html!);
        XElement anchor = Assert.Single(second.Descendants(), node => (string?)node.Attribute("id") == target.Fragment);
        Assert.Equal("Dernière écluse", anchor.Value);
        Assert.Contains(imported.Resources, item => item.Properties == "cover-image" && item.Bytes!.SequenceEqual(cover));
    }

    [Fact]
    public void ReopensChapterAndNavigationWithLegacyNamedEntitiesAndPreservesCdata() {
        var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Named entities", Language = "en" });
        book.AddChapter("main", "EPUB/main.xhtml", "Main", "<p>Placeholder</p>");
        using var source = new MemoryStream();
        book.Save(source);
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            ReplaceEntry(zip, "EPUB/main.xhtml", """
                <!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.1//EN" "http://www.w3.org/TR/xhtml11/DTD/xhtml11.dtd">
                <html xmlns="http://www.w3.org/1999/xhtml"><head><title>Main</title></head>
                <body><p id="start">First&mdash;second &amp; <![CDATA[&nbsp;]]></p></body></html>
                """);
            ReplaceEntry(zip, "EPUB/nav.xhtml", """
                <html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops">
                <head><title>Contents</title></head><body><nav epub:type="toc"><ol>
                <li><a href="main.xhtml#start">Chapter&mdash;One</a></li>
                </ol></nav></body></html>
                """);
        }
        source.Position = 0;
        using var azw3 = new MemoryStream();
        Assert.False(MobiWriter.WriteAzw3(source, azw3, MobiDocument.MaxInputBytes, new EpubAzw3ExportOptions { LossPolicy = OfficeLossPolicy.Fail }).HasLoss);
        azw3.Position = 0;
        var reopened = EpubImport.Import(azw3, "entities.azw3");
        using var epub = new MemoryStream();
        reopened.Value.Save(epub);
        epub.Position = 0;
        EpubDocument imported = EpubDocument.Load(epub);
        Assert.Equal("First—second & &nbsp;", Assert.Single(imported.Chapters).Text);
        var navigation = Assert.Single(imported.TableOfContents);
        Assert.Equal("Chapter—One", navigation.Label);
        Assert.NotEmpty(navigation.Fragment!);
    }

    [Fact]
    public void RejectsEntitiesRedefinedByAnInternalDtdSubset() {
        var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Custom entity", Language = "en" });
        book.AddChapter("main", "EPUB/main.xhtml", "Main", "<p>Placeholder</p>");
        using var source = new MemoryStream();
        book.Save(source);
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            ReplaceEntry(zip, "EPUB/main.xhtml", """
                <!DOCTYPE html [
                  <!ENTITY mdash "different text">
                  <!ENTITY unused "<!DOCTYPE html>">
                ]>
                <html xmlns="http://www.w3.org/1999/xhtml"><head><title>Main</title></head>
                <body><p>First&mdash;second</p></body></html>
                """);
        }
        source.Position = 0;
        using var azw3 = new MemoryStream();
        Assert.Throws<InvalidDataException>(() => MobiWriter.WriteAzw3(source, azw3, MobiDocument.MaxInputBytes, new EpubAzw3ExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Equal(0, azw3.Length);
    }

    [Theory]
    [InlineData(64, "Innermost text")]
    [InlineData(60, "<table><tr><td>Innermost text</td></tr></table>")]
    public void ReopensTheMaximumBodyNestingAndRejectsAnExtraLevel(int divCount, string content) {
        using var source = CreateNestedChapter(divCount);
        using var azw3 = new MemoryStream();
        MobiWriter.WriteAzw3(source, azw3, MobiDocument.MaxInputBytes, new EpubAzw3ExportOptions { LossPolicy = OfficeLossPolicy.Fail });
        azw3.Position = 0;
        var reopened = EpubImport.Import(azw3, "nested.azw3");
        using var epub = new MemoryStream();
        reopened.Value.Save(epub);
        epub.Position = 0;
        Assert.Equal("Innermost text", Assert.Single(EpubDocument.Load(epub).Chapters).Text);

        using var tooDeep = CreateNestedChapter(divCount + 1);
        using var rejected = new MemoryStream();
        Assert.Throws<InvalidDataException>(() => MobiWriter.WriteAzw3(tooDeep, rejected, MobiDocument.MaxInputBytes));
        Assert.Equal(0, rejected.Length);

        MemoryStream CreateNestedChapter(int depth) {
            var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Nested chapter", Language = "en" });
            string body = string.Concat(Enumerable.Repeat("<div>", depth)) + content +
                string.Concat(Enumerable.Repeat("</div>", depth));
            book.AddChapter("main", "EPUB/main.xhtml", "Main", body);
            var source = new MemoryStream();
            book.Save(source);
            source.Position = 0;
            return source;
        }
    }

    [Theory]
    [InlineData(true, "AZW3_SVG_LAYOUT_OMITTED")]
    [InlineData(false, "AZW3_IMAGE_OMITTED")]
    public void ReportsTheActualSvgWrapperLossAndRejectsItInStrictMode(bool includeImage, string lossCode) {
        var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Raster wrapper", Language = "en" });
        byte[] raster = new OfficeRasterImage(4, 4).ToBytes(OfficeImageExportFormat.Png);
        book.AddResource("raster", "EPUB/raster.png", "image/png", raster);
        const string wrapper = """
            <svg xmlns="http://www.w3.org/2000/svg" width="12" height="8" viewBox="0 0 4 4">
              <title>Wrapped raster</title><image href="raster.png"/>
            </svg>
            """;
        book.AddChapter("main", "EPUB/main.xhtml", "Main", wrapper);
        using var source = new MemoryStream();
        book.Save(source);
        if (!includeImage) {
            using var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true);
            ReplaceEntry(zip, "EPUB/main.xhtml",
                "<html xmlns='http://www.w3.org/1999/xhtml'><head><title>Main</title></head><body>" +
                wrapper.Replace("raster.png", "missing.png") + "</body></html>");
        }
        source.Position = 0;
        using var strict = new MemoryStream();
        var error = Assert.Throws<OfficeConversionException>(() => MobiWriter.WriteAzw3(source, strict, MobiDocument.MaxInputBytes, new EpubAzw3ExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Equal(0, strict.Length);
        Assert.Equal(lossCode, Assert.Single(error.Report.Diagnostics).Code);

        source.Position = 0;
        using var azw3 = new MemoryStream();
        Assert.True(MobiWriter.WriteAzw3(source, azw3, MobiDocument.MaxInputBytes).HasLoss);
        azw3.Position = 0;
        var reopened = EpubImport.Import(azw3, "wrapper.azw3");
        using var epub = new MemoryStream();
        reopened.Value.Save(epub);
        epub.Position = 0;
        var imported = EpubDocument.Load(epub, new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
        if (includeImage) {
            Assert.Contains("alt=\"Wrapped raster\"", Assert.Single(imported.Chapters).Html);
            Assert.Contains(imported.Resources, item => item.Bytes?.SequenceEqual(raster) == true);
        } else {
            Assert.Equal("Wrapped raster", Assert.Single(imported.Chapters).Text);
        }
    }

    [Fact]
    public void ReportsUnsupportedEpubFeaturesAndLeavesStrictDestinationUntouched() {
        using var source = new MemoryStream();
        using (var zip = new ZipArchive(source, ZipArchiveMode.Create, leaveOpen: true)) {
            Add("mimetype", "application/epub+zip");
            Add("META-INF/container.xml", """
                <container xmlns="urn:oasis:names:tc:opendocument:xmlns:container" version="1.0">
                  <rootfiles><rootfile full-path="package.opf" media-type="application/oebps-package+xml"/></rootfiles>
                </container>
                """);
            Add("package.opf", """
                <package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="uid">
                  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
                    <dc:identifier id="uid">urn:example:loss</dc:identifier><dc:title>Loss</dc:title><dc:language>en</dc:language>
                    <meta property="rendition:layout">pre-paginated</meta>
                  </metadata>
                  <manifest>
                    <item id="main" href="main.xhtml" media-type="application/xhtml+xml" media-overlay="sync" properties="scripted svg"/>
                    <item id="sync" href="main.smil" media-type="application/smil+xml"/>
                    <item id="alternate" href="alternate.css" media-type="text/css"/>
                    <item id="raster" href="raster.png" media-type="image/png"/>
                  </manifest>
                  <spine><itemref idref="main"/></spine>
                </package>
                """);
            Add("main.xhtml", """
                <x:html xmlns:x="http://www.w3.org/1999/xhtml"><x:head><x:title>Loss</x:title>
                  <x:style>p{ display:grid; color:navy; }</x:style>
                  <x:link rel="alternate stylesheet" title="Alternate" href="alternate.css"/>
                </x:head><x:body>
                  <x:script src="logic.js"/>
                  <svg xmlns="http://www.w3.org/2000/svg"><rect width="8" height="6"/></svg>
                  <svg xmlns="http://www.w3.org/2000/svg" hidden="hidden">
                    <title>Hidden SVG raster</title><image href="raster.png"/>
                  </svg>
                  <x:img hidden="hidden" src="missing.png" alt="Hidden fallback text"/>
                  <x:p hidden="hidden">Only hidden</x:p>
                  <x:p onclick="alert(1)">Visible text</x:p>
                </x:body></x:html>
                """);
            byte[] raster = new OfficeRasterImage(4, 4).ToBytes(OfficeImageExportFormat.Png);
            using (Stream entry = zip.CreateEntry("raster.png").Open()) entry.Write(raster, 0, raster.Length);
            Add("alternate.css", "p{display:none}");
            Add("main.smil", "<smil xmlns='http://www.w3.org/ns/SMIL' version='3.0'/>");

            void Add(string name, string content) {
                using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(content);
            }
        }
        source.Position = 0;
        EpubDocument chapter = EpubDocument.Load(source, new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
        using var strict = new MemoryStream();
        var error = Assert.Throws<OfficeConversionException>(() => chapter.SaveAsAzw3(strict, new EpubAzw3ExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Equal(0, strict.Length);
        string[] codes = error.Report.Diagnostics.Select(d => d.Code).ToArray();
        Assert.Contains("AZW3_SCRIPT_OMITTED", codes);
        Assert.Contains("AZW3_SVG_OMITTED", codes);
        Assert.Contains("AZW3_CSS_OMITTED", codes);
        Assert.Contains("AZW3_STYLESHEET_OMITTED", codes);
        Assert.Contains("AZW3_MEDIA_OVERLAY_OMITTED", codes);
        Assert.Contains("AZW3_FIXED_LAYOUT_APPROXIMATED", codes);

        using var azw3 = new MemoryStream();
        Assert.True(chapter.SaveAsAzw3(azw3).HasLoss);
        azw3.Position = 0;
        var reopened = EpubImport.Import(azw3, "loss.azw3");
        using var result = new MemoryStream();
        reopened.Value.Save(result);
        result.Position = 0;
        var imported = EpubDocument.Load(result, new EpubLoadOptions { IncludeRawHtml = true });
        Assert.Equal("Visible text", Assert.Single(imported.Chapters).Text);
        Assert.DoesNotContain("onclick", imported.Chapters[0].Html);
        Assert.DoesNotContain("<script", imported.Chapters[0].Html);
        Assert.DoesNotContain("Hidden SVG raster", imported.Chapters[0].Html);
        Assert.DoesNotContain("Hidden fallback text", imported.Chapters[0].Html);
    }

    [Fact]
    public void ReopensReversedAndOrdinaryOrderedListsWithTheirOriginalNumbering() {
        var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "List numbering", Language = "en" });
        book.AddChapter("main", "EPUB/main.xhtml", "Main", """
            <ol reversed="reversed" start="5"><li>Fifth</li><li value="2">Second</li></ol>
            <ol><li>First</li><li>Second</li></ol>
            """);
        using var source = new MemoryStream();
        book.Save(source);
        source.Position = 0;
        using var azw3 = new MemoryStream();
        Assert.False(MobiWriter.WriteAzw3(source, azw3, MobiDocument.MaxInputBytes, new EpubAzw3ExportOptions { LossPolicy = OfficeLossPolicy.Fail }).HasLoss);

        azw3.Position = 0;
        var reopened = EpubImport.Import(azw3, "lists.azw3");
        using var result = new MemoryStream();
        reopened.Value.Save(result);
        result.Position = 0;
        var imported = EpubDocument.Load(result, new EpubLoadOptions { IncludeRawHtml = true });
        XNamespace html = "http://www.w3.org/1999/xhtml";
        var lists = XDocument.Parse(Assert.Single(imported.Chapters).Html!).Descendants(html + "ol").ToArray();
        Assert.Equal(2, lists.Length);
        Assert.NotNull(lists[0].Attribute("reversed"));
        Assert.Equal("5", (string?)lists[0].Attribute("start"));
        Assert.Equal("2", (string?)lists[0].Elements(html + "li").Last().Attribute("value"));
        Assert.Null(lists[1].Attribute("reversed"));
    }

    [Fact]
    public void WritesMissingImageFallbacksWithTheSanitizedStyleAndClass() {
        var book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Image fallbacks", Language = "en" });
        book.AddChapter("main", "EPUB/main.xhtml", "Main", "<p>Placeholder</p>");
        using var source = new MemoryStream();
        book.Save(source);
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            ReplaceEntry(zip, "EPUB/main.xhtml", """
                <html xmlns="http://www.w3.org/1999/xhtml">
                <head><title>Main</title><style>.suppressed{display:none;}</style></head>
                <body>
                  <img id="inline" src="missing.png" style="display:none;position:fixed" alt="Inline fallback" />
                  <img id="classified" src="missing.png" class="suppressed" alt="Class fallback" />
                  <img id="explicit" src="missing.png" hidden="hidden" style="color:red" alt="Explicit fallback" />
                </body></html>
                """);
        }
        source.Position = 0;
        using var azw3 = new MemoryStream();
        var report = MobiWriter.WriteAzw3(source, azw3, MobiDocument.MaxInputBytes);
        Assert.Contains(report.Diagnostics, item => item.Code == "AZW3_IMAGE_OMITTED");

        // Inspect the written KF8 artifact before the reader omits explicitly hidden markup.
        var database = new PalmDatabase(azw3.ToArray(), CancellationToken.None);
        var header = new MobiHeader(database, 0, CancellationToken.None);
        var flows = Kf8Content.ReadFlowTable(database, header);
        byte[] text = PalmDocText.Read(database, header, header.Length, CancellationToken.None);
        var content = new Kf8Content(database, header, text, flows, CancellationToken.None);
        XNamespace html = "http://www.w3.org/1999/xhtml";
        var spans = XDocument.Parse(Encoding.UTF8.GetString(Assert.Single(content.Parts)))
            .Descendants(html + "span").ToDictionary(element => element.Attribute("id")!.Value);
        Assert.Equal("Inline fallback", spans["inline"].Value);
        Assert.Equal("display:none;", (string?)spans["inline"].Attribute("style"));
        Assert.Equal("Class fallback", spans["classified"].Value);
        Assert.Equal("suppressed", (string?)spans["classified"].Attribute("class"));
        Assert.Contains(".suppressed{display:none;}", Encoding.UTF8.GetString(text));
        Assert.NotNull(spans["explicit"].Attribute("hidden"));
        Assert.Equal("color:red;display:none!important;", (string?)spans["explicit"].Attribute("style"));
    }

    private static void ReplaceEntry(ZipArchive archive, string path, string content) {
        archive.GetEntry(path)!.Delete();
        using var writer = new StreamWriter(archive.CreateEntry(path).Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    private static Dictionary<int, byte[]> ReadExth(byte[] book, int header) {
        int exth = header + 16 + Read32(book, header + 20);
        int count = Read32(book, exth + 8);
        int offset = exth + 12;
        var entries = new Dictionary<int, byte[]>();
        for (int i = 0; i < count; i++) {
            int length = Read32(book, offset + 4);
            entries[Read32(book, offset)] = book.AsSpan(offset + 8, length - 8).ToArray();
            offset += length;
        }
        return entries;
    }

    private static int Read32(byte[] data, int offset) => BinaryPrimitives.ReadInt32BigEndian(data.AsSpan(offset));
    private static int Read16(byte[] data, int offset) => BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(offset));
}
