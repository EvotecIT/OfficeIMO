using System.Text;

namespace OfficeIMO.Epub.Tests;

public sealed class NavigationTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NavigationLabelsAndTargetsAreIndependentOfSpineOrder(bool modern) {
        const string nav = """
            <html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops">
              <head><title>Contents</title></head><body><nav epub:type="toc"><ol>
                <li><a href="../bay.xhtml#pier"><img src="../pier.gif" alt="The pier"/></a></li>
                <li><a href="../hill.xhtml">Summit</a></li>
              </ol></nav></body>
            </html>
            """;
        const string ncx = """
            <ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1"><navMap>
              <navPoint id="p" playOrder="1"><navLabel><text>The pier</text></navLabel><content src="../bay.xhtml#pier"/></navPoint>
              <navPoint id="s" playOrder="2"><navLabel><text>Summit</text></navLabel><content src="../hill.xhtml"/></navPoint>
            </navMap></ncx>
            """;
        string contents = modern
            ? """<item id="toc" href="nav/index.xhtml" media-type="application/xhtml+xml" properties="nav"/>"""
            : """<item id="toc" href="nav/index.ncx" media-type="application/x-dtbncx+xml"/>""";
        string package = $"""
            <package xmlns="http://www.idpf.org/2007/opf" version="{(modern ? "3.0" : "2.0")}" unique-identifier="id">
              <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
                <dc:title>Coast path</dc:title><dc:language>en</dc:language><dc:identifier id="id">coast</dc:identifier>
              </metadata>
              <manifest>{contents}
                <item id="bay" href="bay.xhtml" media-type="application/xhtml+xml"/>
                <item id="hill" href="hill.xhtml" media-type="application/xhtml+xml"/>
                <item id="picture" href="pier.gif" media-type="image/gif"/>
              </manifest>
              <spine {(modern ? "" : "toc=\"toc\"")}><itemref idref="hill"/><itemref idref="bay"/></spine>
            </package>
            """;
        static (string, byte[]) Part(string path, string value) => (path, Encoding.UTF8.GetBytes(value));
        using var input = new MemoryStream();
        var parts = new[] {
            Part("mimetype", "application/epub+zip"),
            Part("META-INF/container.xml", """
                <container xmlns="urn:oasis:names:tc:opendocument:xmlns:container" version="1.0">
                  <rootfiles><rootfile full-path="Book/main.opf" media-type="application/oebps-package+xml"/></rootfiles>
                </container>
                """),
            Part("Book/main.opf", package),
            Part("Book/bay.xhtml", """<html xmlns="http://www.w3.org/1999/xhtml"><body><p id="pier">Tide pools</p></body></html>"""),
            Part("Book/hill.xhtml", """<html xmlns="http://www.w3.org/1999/xhtml"><body><p>High trail</p></body></html>"""),
            ("Book/pier.gif", Convert.FromBase64String("R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==")),
            modern ? Part("Book/nav/index.xhtml", nav) : Part("Book/nav/index.ncx", ncx)
        };
        using (var zip = new ZipArchive(input, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach (var (path, bytes) in parts) {
                using var entry = zip.CreateEntry(path, CompressionLevel.NoCompression).Open();
                entry.Write(bytes, 0, bytes.Length);
            }
        }
        input.Position = 0;
        var book = EpubDocument.Load(input);
        Assert.Equal(new[] { "hill", "bay" }, book.Chapters.Select(chapter => chapter.ManifestId));
        Assert.Contains("High trail", book.Chapters[0].Text);
        var pier = book.TableOfContents[0];
        Assert.Equal("Book/bay.xhtml", pier.Target);
        Assert.Equal("pier", pier.Fragment);
        Assert.Equal("The pier", pier.Label);
        Assert.Equal("Summit", book.TableOfContents[1].Label);
    }
}
