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
        var book = EpubPublication.Create("Le canal oublié", "fr");
        book.AddCreator("author1", new EpubContributorMetadata { Name = "Ada Reader" });
        book.AddCreator("author2", new EpubContributorMetadata { Name = "Jo Chen" });
        byte[] cover = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(200, 300), OfficeImageExportFormat.Png);
        book.AddResource("cover", "EPUB/figures/cover.png", "image/png", cover);
        book.SetCoverImage("cover");
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "OfficeIMOBaselineSans-Regular.ttf"));
        book.AddResource("font", "EPUB/fonts/reading.ttf", "font/ttf", font);
        book.AddStylesheet("reading", "EPUB/css/reading.css",
            "@font-face{font-family:Reading;src:url('../fonts/reading.ttf')}p{font-family:Reading;color:#123456}");
        string longText = string.Concat(Enumerable.Repeat("Écluse navigable 山🙂. ", 400));
        book.AddChapter("one", "EPUB/one.xhtml", "Entrée",
            "<h1 id='start'>Canal</h1><h2 id='links'>Liens</h2><p><a href='two%20canal.xhtml#écluse'>Traversez</a></p><h2 id='route'>Trajet</h2><p>" + longText + "</p>", new[] { "reading" });
        book.AddChapter("two", "EPUB/two canal.xhtml", "Sortie",
            "<p>Déjà passé 🙂.</p><h2 id='écluse'>Dernière écluse</h2><p><img src='figures/cover.png' alt='Canal' /></p><h3 id='arrivee'>Arrivée</h3>");
        book.SetNavigation(new[] {
            new EpubNavigationEntry("Entrée", "EPUB/one.xhtml#start", new[] {
                new EpubNavigationEntry("Liens", "EPUB/one.xhtml#links"),
                new EpubNavigationEntry("Trajet", "EPUB/one.xhtml#route")
            }),
            new EpubNavigationEntry("Dernière écluse", "EPUB/two%20canal.xhtml#%C3%A9cluse",
                new[] { new EpubNavigationEntry("Arrivée", "EPUB/two%20canal.xhtml#arrivee") })
        });
        using var source = new MemoryStream();
        book.Save(source);
        source.Position = 0;
        using var azw3 = new MemoryStream();
        OfficeConversionReport report = MobiWriter.WriteAzw3(source, azw3);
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
        var reopened = MobiReader.Import(azw3, "canal.azw3");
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
        Assert.Equal(Path.GetFileName(target.Target) + "#" + target.Fragment, (string?)link.Attribute("href"));
        var second = XDocument.Parse(imported.Chapters[1].Html!);
        XElement anchor = Assert.Single(second.Descendants(), node => (string?)node.Attribute("id") == target.Fragment);
        Assert.Equal("Dernière écluse", anchor.Value);
        Assert.Contains(imported.Resources, item => item.Properties == "cover-image" && item.Data!.SequenceEqual(cover));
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
            byte[] raster = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4), OfficeImageExportFormat.Png);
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
        var error = Assert.Throws<OfficeConversionException>(() => MobiWriter.WriteAzw3(chapter, strict, failOnLoss: true));
        Assert.Equal(0, strict.Length);
        string[] codes = error.Report.Diagnostics.Select(d => d.Code).ToArray();
        Assert.Contains("AZW3_SCRIPT_OMITTED", codes);
        Assert.Contains("AZW3_SVG_OMITTED", codes);
        Assert.Contains("AZW3_CSS_OMITTED", codes);
        Assert.Contains("AZW3_STYLESHEET_OMITTED", codes);
        Assert.Contains("AZW3_MEDIA_OVERLAY_OMITTED", codes);
        Assert.Contains("AZW3_FIXED_LAYOUT_APPROXIMATED", codes);

        using var azw3 = new MemoryStream();
        Assert.True(MobiWriter.WriteAzw3(chapter, azw3).HasLoss);
        azw3.Position = 0;
        var reopened = MobiReader.Import(azw3, "loss.azw3");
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
