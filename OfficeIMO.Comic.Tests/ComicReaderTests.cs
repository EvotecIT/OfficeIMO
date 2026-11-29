using System.IO.Compression;
using OfficeIMO.Epub;

namespace OfficeIMO.Comic.Tests;

public sealed class ComicReaderTests {
    [Theory]
    [InlineData("harbour.cbz", "harbour.cbz")]
    [InlineData("harbour.cbt", "harbour.cbt")]
    [InlineData("harbour.cb7", "harbour.cb7")]
    [InlineData("harbour.cbr", "harbour.cbr")]
    [InlineData("harbour.cbz", "harbour.cbr")]
    [InlineData("harbour.cb7", "harbour.cbr")]
    public void ImportsProducerComicsInNumericOrderWithBookmarksAndCanvases(string fixture, string name) {
        using Stream source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", fixture));
        var imported = ComicReader.Import(source, name);
        using var artifact = new MemoryStream();
        imported.Value.Save(artifact);
        artifact.Position = 0;
        var book = EpubDocument.Load(artifact, new EpubLoadOptions { IncludeRawHtml = true, IncludeResourceData = true });
        Assert.Equal("The Harbour Comic", book.Title);
        Assert.Equal("Ada Reader", book.Creator);
        Assert.Equal(new[] { "Cover", "The Signal", "The Ending" }, book.TableOfContents.Select(item => item.Label));
        Assert.Equal(3, book.Chapters.Count);
        Assert.All(book.Chapters, chapter => Assert.True(chapter.IsFixedLayout));
        Assert.Contains("width=120", book.Chapters[1].Html);
        Assert.Contains("width=144", book.Chapters[2].Html);
        Assert.Contains(book.Resources, item => item.Path.EndsWith("image-1.png", StringComparison.Ordinal) && item.Properties == "cover-image");
    }

    [Fact]
    public void CbzOutputLimitLeavesTheCallerDestinationIntact() {
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.cbt"));
        using var output = new MemoryStream();
        output.WriteByte(42);
        output.Position = 0;

        var error = Assert.Throws<InvalidDataException>(() => ComicWriter.ExportCbz(source, "harbour.cbt", output, maximumOutputBytes: 32));

        Assert.Contains("output limit", error.Message, StringComparison.Ordinal);
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Fact]
    public void CbtExportRequiresTruncationBeforeOverwritingASeekableDestination() {
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.cbt"));
        byte[] original = Enumerable.Repeat((byte)42, 8192).ToArray();
        using var output = new NonResizableStream((byte[])original.Clone());

        Assert.Throws<NotSupportedException>(() => ComicWriter.ExportCbz(source, "harbour.cbt", output));

        Assert.Equal(original, output.ToArray());
    }

    private sealed class NonResizableStream(byte[] contents) : MemoryStream(contents, writable: true) {
        public override void SetLength(long value) => throw new NotSupportedException("This destination cannot be resized.");
    }

    [Fact]
    public void CbzExportRejectsLinkedCbtPagesBeforeChangingTheDestination() {
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour-linked.cbt"));
        using var output = new MemoryStream();
        output.WriteByte(42);
        output.Position = 0;

        var error = Assert.Throws<InvalidDataException>(() => ComicWriter.ExportCbz(source, "harbour-linked.cbt", output, failOnLoss: true));

        Assert.Contains("page3.png", error.Message, StringComparison.Ordinal);
        Assert.Contains("hard link", error.Message, StringComparison.Ordinal);
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Fact]
    public void StrictCbzExportReportsHiddenMembersBeforeChangingTheDestination() {
        using var source = new MemoryStream();
        using (Stream fixture = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.cbz")))
            fixture.CopyTo(source);
        string[] hiddenPaths = { ".page3.png", "__MACOSX/cover.png" };
        source.Position = 0;
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            foreach (string path in hiddenPaths) {
                using Stream page = zip.GetEntry("cover.png")!.Open();
                using Stream entry = zip.CreateEntry(path).Open();
                page.CopyTo(entry);
            }
        }
        source.Position = 0;
        using var output = new MemoryStream();
        output.WriteByte(42);
        output.Position = 0;

        var error = Assert.Throws<OfficeConversionException>(() => ComicWriter.ExportCbz(source, "harbour.cbz", output, failOnLoss: true));

        Assert.Equal(hiddenPaths, error.Report.Diagnostics.Where(diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission)
            .Select(diagnostic => diagnostic.Location).OrderBy(path => path, StringComparer.Ordinal));
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Fact]
    public void Rar4NamedCbrRetainsTheUnsupportedVersionDiagnostic() {
        using Stream source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "Fixtures", "legacy.rar"));
        var error = Assert.Throws<NotSupportedException>(() => ComicReader.Import(source, "legacy.cbr"));
        Assert.Contains("RAR 4 not supported", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RejectsGifHeaderWithoutFrameData() {
        using var source = new MemoryStream();
        using (var zip = new ZipArchive(source, ZipArchiveMode.Create, leaveOpen: true))
        using (Stream entry = zip.CreateEntry("1.gif").Open()) {
            // Valid GIF signature and logical screen alone do not constitute an image.
            byte[] header = { 71, 73, 70, 56, 57, 97, 1, 0, 1, 0, 0, 0, 0 };
            entry.Write(header, 0, header.Length);
        }
        source.Position = 0;
        Assert.Throws<InvalidDataException>(() => ComicReader.Import(source));
    }
}
