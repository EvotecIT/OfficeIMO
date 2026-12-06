using System.Text;
using System.Xml;
using OfficeIMO.Epub;

namespace OfficeIMO.Fb2.Tests;

public sealed class Fb2ReaderTests {
    [Fact]
    public void LargeUnrelatedZipMembersDoNotCountTowardTheBooksExpansionLimit() {
        using var archive = new MemoryStream();
        using (var zip = new System.IO.Compression.ZipArchive(archive, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true)) {
            using (Stream book = zip.CreateEntry("harbour.fb2").Open())
            using (Stream fixture = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.fb2")))
                fixture.CopyTo(book);
            var block = new byte[1024 * 1024];
            foreach (string name in new[] { "extras/one.bin", "extras/two.bin" }) {
                using Stream extra = zip.CreateEntry(name).Open();
                for (int index = 0; index < 20; index++) extra.Write(block, 0, block.Length);
            }
        }
        archive.Position = 0;

        Assert.Equal("Harbour Signal", Fb2Reader.Import(archive, "harbour.fb2.zip").Value.Title);
    }

    [Theory]
    [InlineData("harbour.fb2")]
    [InlineData("harbour.fb2.zip")]
    public void ImportsCalibreBookAndItsZipWithImagesAndLinks(string name) {
        using Stream source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", name));
        var imported = Fb2Reader.Import(source, name);
        using var artifact = new MemoryStream();
        imported.Value.Save(artifact);
        artifact.Position = 0;
        var book = EpubDocument.Load(artifact, new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
        Assert.Equal("Harbour Signal", book.Title);
        Assert.Equal("Ada Reader", book.Creator);
        Assert.Contains(book.Metadata, item => item.Name == "publisher" && item.Value == "Signal Press");
        Assert.Contains(book.Resources, item => item.Properties == "cover-image" && item.Data?.Length > 0);
        var body = book.Chapters.Single(chapter => chapter.Text.Contains("Signal received."));
        Assert.Contains("https://example.org/reference", body.Html);
        Assert.Contains("image-2.png", body.Html);
    }

    [Fact]
    public void RejectsDoctypeBeforeResolvingEntities() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(
            "<!DOCTYPE FictionBook [<!ENTITY sample 'injected'>]><FictionBook xmlns='http://www.gribuser.ru/xml/fictionbook/2.0'><body>&sample;</body></FictionBook>"));
        Assert.Throws<XmlException>(() => Fb2Reader.Import(source));
    }

    [Theory]
    [InlineData("#foot")]
    [InlineData("#%66oot")]
    public void PreservesNestedContentsAndLinksIntoTheNotesBody(string target) {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes($$"""
            <FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
              <description><title-info><book-title>Notes</book-title><date value="2024-01-02"/><lang>en</lang></title-info>
                <publish-info><year>1999</year></publish-info></description>
              <body><section id="start"><title><p>Opening</p><p>Signal</p></title><section><title><p>Nested</p></title>
              <p style="callout"><a l:href="{{target}}">Note</a> <a l:href="file:///private/note">Local file</a></p></section></section></body>
              <body name="notes" xml:lang="fr"><section id="foot"><title><p>Footnote</p></title><p>Note body.</p></section></body>
            </FictionBook>
            """));
        var imported = Fb2Reader.Import(source);
        Assert.Contains(imported.Report.Diagnostics, item => item.Code == "FB2_LINK_OMITTED" && item.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(imported.Report.Diagnostics, item => item.Code == "FB2_STYLE_OMITTED" && item.Location == "p/@style");
        using var output = new MemoryStream();
        imported.Value.Save(output);
        output.Position = 0;
        var book = EpubDocument.Load(output, new EpubLoadOptions { IncludeRawHtml = true });
        Assert.Equal("2024-01-02", Assert.Single(book.Metadata, entry => entry.Name == "date").Value);
        Assert.Equal("Opening Signal", book.TableOfContents[0].Children[0].Label);
        Assert.Equal("Nested", book.TableOfContents[0].Children[0].Children[0].Label);
        Assert.Contains("body-2.xhtml#fb2-3", book.Chapters[0].Html);
        Assert.DoesNotContain("file:", book.Chapters[0].Html);
        Assert.Contains("Note body.", book.Chapters[1].Text);
        Assert.Contains("xml:lang=\"fr\"", book.Chapters[1].Html);
    }
}
