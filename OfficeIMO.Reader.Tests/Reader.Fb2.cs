using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using OfficeIMO.Reader.Archives;
using System.IO.Compression;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderFb2Tests {
    [Fact]
    public void ArchiveDelegatesCompoundFictionBookNameToTheRegisteredReader() {
        string path = Path.Combine(AppContext.BaseDirectory, "EbookFixtures", "harbour.fb2.zip");
        using var collection = new MemoryStream();
        using (var archive = new ZipArchive(collection, ZipArchiveMode.Create, leaveOpen: true)) {
            using Stream member = archive.CreateEntry("books/harbour.fb2.zip").Open();
            using Stream fixture = File.OpenRead(path);
            fixture.CopyTo(member);
        }
        collection.Position = 0;
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddAllOfficeIMOHandlers(new ReaderAllOptions {
                Archives = new ReaderArchiveOptions { ReadNestedArchives = false }
            })
            .Build();

        OfficeDocumentReadResult result = reader.ReadDocument(collection, "collection.zip");

        OfficeDocumentNestedResult book = Assert.Single(result.NestedDocuments);
        Assert.Equal("collection.zip::books/harbour.fb2.zip", book.Path);
        Assert.Equal(ReaderInputKind.Fb2, book.Document.Kind);
        Assert.NotEmpty(book.Document.Pages);
        Assert.Equal(OfficeDocumentPageProvenance.LogicalContainer, book.Document.GetPageProvenance());
    }

    [Fact]
    public void ImportedChaptersRetainSourceKindAndLogicalPageProvenance() {
        string path = Path.Combine(AppContext.BaseDirectory, "EbookFixtures", "harbour.fb2.zip");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();

        using var source = File.OpenRead(path);
        OfficeDocumentReadResult result = reader.ReadDocument(source, Path.GetFileName(path), new ReaderOptions { ComputeHashes = true });

        Assert.Equal(ReaderInputKind.Fb2, result.Kind);
        Assert.NotEmpty(result.Pages);
        Assert.Equal(OfficeDocumentPageProvenance.LogicalContainer, result.GetPageProvenance());
        Assert.NotEmpty(result.Chunks);
        Assert.False(string.IsNullOrWhiteSpace(result.Source.SourceHash));
        Assert.All(result.Chunks, chunk => {
            Assert.Equal(ReaderInputKind.Fb2, chunk.Kind);
            Assert.Equal(result.Source.SourceHash, chunk.SourceHash);
            Assert.Equal(DocumentReaderEngine.ComputeChunkHash(chunk), chunk.ChunkHash);
        });
    }
}
