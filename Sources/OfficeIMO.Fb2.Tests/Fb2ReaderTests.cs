using System.Text;
using OfficeIMO.Epub;

namespace OfficeIMO.Fb2.Tests;

public sealed class Fb2ReaderTests {
    [Fact]
    public async Task AsyncReaderStartsAtTheCurrentPositionAndReportsOnce() {
        byte[] book = Encoding.UTF8.GetBytes("prefix<FictionBook xmlns='http://www.gribuser.ru/xml/fictionbook/2.0'><body><section><p>News</p></section></body></FictionBook>");
        using var source = new MemoryStream(book) { Position = 6 };
        int reports = 0;
        using var document = await Fb2Document.LoadAsync(source, new Fb2LoadOptions { SourceName = "news.fb2", OnReport = _ => reports++ });
        Assert.Equal("news.fb2", document.SourceName);
        Assert.Equal(1, reports);
        Assert.True(source.CanRead);
        source.Position = 6;
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Fb2Document.LoadAsync(source, cancellationToken: new CancellationToken(true)));
        Assert.Equal(6, source.Position);
    }

    [Theory]
    [InlineData(".signal\u00a0 { font-weight: bold }")]
    [InlineData(".signal { font-weight: bold\u00a0 }")]
    public void NonBreakingSpaceIsPartOfTheCssIdentifier(string rule) {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes($"""
            <FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0">
              <stylesheet type="text/css">{rule}</stylesheet>
              <body><section><p><style name="signal">Flash</style></p></section></body>
            </FictionBook>
            """));
        var imported = EpubImport.Import(source);
        using var package = new MemoryStream();
        imported.Value.Save(package);
        package.Position = 0;
        var book = EpubDocument.Load(package, new EpubLoadOptions { IncludeRawHtml = true });
        string html = book.Chapters[0].Html!;
        Assert.Contains("Flash", html);
        Assert.DoesNotContain("<strong>", html);
        Assert.Contains(imported.Report.Diagnostics, item => item.Code == "FB2_STYLE_OMITTED");
    }

    [Fact]
    public void NamedAndInlineFormattingSurviveWithoutExternalStyleResources() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes("""
            <FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
              <stylesheet type="text/css">.signal { font-weight: bold; background: url(https://example.org/bg); }</stylesheet>
              <body><section><title><p>Beacon</p></title>
                <p style="text-align: center"><style name="signal">Flash</style><image l:href="#light"/></p>
              </section></body>
              <binary id="light" content-type="image/png">iVBORw0KGgoAAAANSUhEUgAAAAQAAAAECAIAAAAmkwkpAAAAEUlEQVR4nGP4/64BjhiI4wAA+XEm0Utcx+UAAAAASUVORK5CYII=</binary>
            </FictionBook>
            """));
        var imported = EpubImport.Import(source);
        using var package = new MemoryStream();
        imported.Value.Save(package);
        package.Position = 0;
        var book = EpubDocument.Load(package, new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
        string html = book.Chapters[0].Html!;
        Assert.Contains("<strong>Flash</strong>", html);
        Assert.Contains("text-align: center", html);
        Assert.DoesNotContain("example.org", html);
        Assert.Contains("image-1.png", html);
        Assert.Equal(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAQAAAAECAIAAAAmkwkpAAAAEUlEQVR4nGP4/64BjhiI4wAA+XEm0Utcx+UAAAAASUVORK5CYII="),
            Assert.Single(book.Resources, resource => resource.MediaType == "image/png").Bytes);
        Assert.Contains(imported.Report.Diagnostics, item => item.Code == "FB2_STYLE_OMITTED");
    }

    [Theory]
    [InlineData("image/jpg")]
    [InlineData(" Image/JPEG ")]
    public void PicturesWithACommonJpegLabelAreKept(string label) {
        byte[] picture = Convert.FromBase64String(
            "/9j/wAARCAABAAEDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2Jygg"
            + "kKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo"
            + "6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGR"
            + "omJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3"
            + "+Pn6/9sAQwAbGxsbGxsvGxsvQi8vL0JZQkJCQllwWVlZWVlwiHBwcHBwcIiIiIiIiIiIo6Ojo6Ojvr6+vr7V1dXV1dXV1dXV/9sAQwEhIyM2MjZdMjJd35d8l9/f39/f39/f39/f39/f39/f39/f39"
            + "/f39/f39/f39/f39/f39/f39/f39/f39/f39/f/90ABAAB/9oADAMBAAIRAxEAPwDpaKKKAP/Z");
        using var source = new MemoryStream(Encoding.UTF8.GetBytes($"""
            <FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
              <body><section><p>Text<image l:href="#photo"/></p></section></body>
              <binary id="photo" content-type="{label}">{Convert.ToBase64String(picture)}</binary>
            </FictionBook>
            """));
        using var package = new MemoryStream();
        EpubImport.Import(source).Value.Save(package);
        package.Position = 0;

        var book = EpubDocument.Load(package, new EpubLoadOptions { IncludeResourceData = true });

        Assert.Equal(picture, Assert.Single(book.Resources, resource => resource.MediaType == "image/jpeg").Bytes);
    }

    [Fact]
    public void LargeUnrelatedZipMembersDoNotCountTowardTheBooksExpansionLimit() {
        string book = Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.fb2");
        const int extraBytes = 20 * 1024 * 1024;
        using var archive = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Zip, archive, new[] {
            OfficeIMO.Archives.ArchiveWriteEntry.File("harbour.fb2", File.ReadAllBytes(book)),
            OfficeIMO.Archives.ArchiveWriteEntry.File("extras/one.bin", () => new MemoryStream(new byte[extraBytes])),
            OfficeIMO.Archives.ArchiveWriteEntry.File("extras/two.bin", () => new MemoryStream(new byte[extraBytes]))
        });
        archive.Position = 0;

        Assert.Equal("Harbour Signal", EpubImport.Import(archive, "harbour.fb2.zip").Value.Title);
    }

    [Theory]
    [InlineData("harbour.fb2")]
    [InlineData("harbour.fb2.zip")]
    public void ImportsCalibreBookAndItsZipWithImagesAndLinks(string name) {
        using Stream source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", name));
        var imported = EpubImport.Import(source, name);
        using var artifact = new MemoryStream();
        imported.Value.Save(artifact);
        artifact.Position = 0;
        var book = EpubDocument.Load(artifact, new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
        Assert.Equal("Harbour Signal", book.Title);
        Assert.Equal("Ada Reader", book.Creator);
        Assert.Contains(book.Metadata, item => item.Name == "publisher" && item.Value == "Signal Press");
        Assert.Contains(book.Resources, item => item.Properties == "cover-image" && item.Bytes?.Length > 0);
        var body = book.Chapters.Single(chapter => chapter.Text.Contains("Signal received."));
        Assert.Contains("https://example.org/reference", body.Html);
        Assert.Contains("image-2.png", body.Html);
    }

    [Fact]
    public void RejectsDoctypeBeforeResolvingEntities() {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(
            "<!DOCTYPE FictionBook [<!ENTITY sample 'injected'>]><FictionBook xmlns='http://www.gribuser.ru/xml/fictionbook/2.0'><body>&sample;</body></FictionBook>"));
        Assert.Equal(OfficeLimitOwners.Fb2, Assert.Throws<OfficeInvalidFileException>(() => EpubImport.Import(source)).Owner);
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
              <p style="callout"><a type="note" l:href="{{target}}">Note</a> <a l:href="file:///private/note">Local file</a></p></section></section></body>
              <body name="notes" xml:lang="fr"><section id="foot"><title><p>Footnote</p></title><p>Note body.</p></section></body>
            </FictionBook>
            """));
        var imported = EpubImport.Import(source);
        Assert.Contains(imported.Report.Diagnostics, item => item.Code == "FB2_LINK_OMITTED" && item.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(imported.Report.Diagnostics, item => item.Code == "FB2_STYLE_OMITTED" && item.Location == "p/@style");
        using var output = new MemoryStream();
        imported.Value.Save(output);
        output.Position = 0;
        var book = EpubDocument.Load(output, new EpubLoadOptions { IncludeRawHtml = true });
        Assert.Equal("2024-01-02", Assert.Single(book.Metadata, entry => entry.Name == "date").Value);
        Assert.Equal("Opening Signal", book.TableOfContents[0].Children[0].Label);
        Assert.Equal("Nested", book.TableOfContents[0].Children[0].Children[0].Label);
        Assert.Contains("role=\"doc-noteref\"", book.Chapters[0].Html);
        Assert.Contains("body-2.xhtml#fb2-3", book.Chapters[0].Html);
        Assert.DoesNotContain("file:", book.Chapters[0].Html);
        Assert.Contains("Note body.", book.Chapters[1].Text);
        Assert.Contains("xml:lang=\"fr\"", book.Chapters[1].Html);
    }
}
