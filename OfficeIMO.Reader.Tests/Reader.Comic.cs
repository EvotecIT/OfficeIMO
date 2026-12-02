using OfficeIMO.Archives;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderComicTests {
    [Theory]
    [InlineData("harbour.cbz", "officeimo.reader.cbz")]
    [InlineData("harbour.cb7", "officeimo.reader.cb7")]
    [InlineData("harbour.cbt", "officeimo.reader.cbt")]
    [InlineData("harbour.cbr", "officeimo.reader.cbr")]
    public void ImportedChaptersRetainSourceKindAndLogicalPageProvenance(string name, string handler) {
        string path = Path.Combine(AppContext.BaseDirectory, "EbookFixtures", name);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();

        using var source = File.OpenRead(path);
        OfficeDocumentReadResult result = reader.ReadDocument(source, Path.GetFileName(path), new ReaderOptions { ComputeHashes = true });

        Assert.Equal(ReaderInputKind.Comic, result.Kind);
        Assert.Contains(handler, result.CapabilitiesUsed);
        Assert.NotEmpty(result.Pages);
        Assert.Equal(OfficeDocumentPageProvenance.LogicalContainer, result.GetPageProvenance());
        Assert.NotEmpty(result.Chunks);
        Assert.False(string.IsNullOrWhiteSpace(result.Source.SourceHash));
        Assert.All(result.Chunks, chunk => {
            Assert.Equal(ReaderInputKind.Comic, chunk.Kind);
            Assert.Equal(result.Source.SourceHash, chunk.SourceHash);
            Assert.Equal(DocumentReaderEngine.ComputeChunkHash(chunk), chunk.ChunkHash);
        });
    }

    [Theory]
    [InlineData("harbour.cbz")]
    [InlineData("harbour.cb7")]
    public void PreferContentRecognizesMislabeledCbrAsAComic(string fixture) {
        var reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "EbookFixtures", fixture));
        var result = reader.ReadDocument(source, "harbour.cbr", new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent });

        Assert.Equal(ReaderInputKind.Comic, result.Kind);
        Assert.Contains("officeimo.reader.cbr", result.CapabilitiesUsed);
        Assert.Equal(3, result.Pages.Count);
    }

    [Theory]
    [InlineData("harbour-aes.cbz", ".cb7")]
    [InlineData("harbour-aes.cb7", ".cbz")]
    [InlineData("harbour-aes-content-marker.cb7", ".cbz")]
    public void PreferContentPreservesComicCredentialsWithOtherComicHandlersReplaced(string fixture, string replaced) {
        string path = Path.Combine(AppContext.BaseDirectory, "EbookFixtures", fixture);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddAllOfficeIMOHandlers()
            .AddHandler(new ReaderHandlerRegistration {
                Id = "custom.comic", Kind = ReaderInputKind.Comic, Extensions = new[] { ".cbr", replaced },
                ReadPath = static (_, _, _) => Array.Empty<ReaderChunk>()
            }, replaceExisting: true)
            .Build();
        var options = new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent };

        var missing = Assert.Throws<ArchivePasswordException>(() => reader.ReadDocument(path, options));
        Assert.Equal(ReaderErrorCodes.PasswordRequired, reader.ClassifyReadError(missing, path));
        options.OpenPassword = "incorrect-fixture-password";
        var invalid = Assert.Throws<ArchivePasswordException>(() => reader.ReadDocument(path, options));
        Assert.Equal(ReaderErrorCodes.InvalidPassword, reader.ClassifyReadError(invalid, path));

        options.OpenPassword = "officeimo-fixture-comic";
        var result = reader.ReadDocument(path, options);
        Assert.Equal(ReaderInputKind.Comic, result.Kind);
        Assert.Equal(3, result.Pages.Count);
    }

    [Theory]
    [InlineData("harbour-aes-content-marker.cb7", "book.cbr", ReaderInputKind.Comic, 3)]
    [InlineData("harbour-aes-content-marker.cb7", "book.7z", ReaderInputKind.Pdf, 0)]
    [InlineData("text-aes-content-marker.7z", "document.cb7", ReaderInputKind.Pdf, 0)]
    [InlineData("text-aes-content-marker.7z", "document.cbr", ReaderInputKind.Pdf, 0)]
    public void PreferContentAdmitsAConfirmedSevenZipComicOnlyWithComicIntent(
        string fixture, string sourceName, ReaderInputKind expectedKind, int pages) {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddAllOfficeIMOHandlers()
            .AddHandler(new ReaderHandlerRegistration {
                Id = "test.detected-pdf", Kind = ReaderInputKind.Pdf, Extensions = new[] { ".pdf" },
                ReadDocumentStream = static (_, name, _, _) => new OfficeDocumentReadResult {
                    Kind = ReaderInputKind.Pdf, Source = new OfficeDocumentSource { Path = name }
                }
            }, replaceExisting: true)
            .Build();
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "EbookFixtures", fixture));
        var result = reader.ReadDocument(source, sourceName, new ReaderOptions {
            DetectionMode = ReaderDetectionMode.PreferContent, OpenPassword = "officeimo-fixture-comic"
        });

        Assert.Equal(expectedKind, result.Kind);
        Assert.Equal(pages, result.Pages.Count);
    }

    [Theory]
    [InlineData(null, ReaderErrorCodes.PasswordRequired)]
    [InlineData("incorrect-fixture-password", ReaderErrorCodes.InvalidPassword)]
    public void PreferContentPreservesPasswordDiagnosticsForAnEncryptedSevenZipCbr(string? password, string expectedCode) {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();
        using var source = File.OpenRead(Path.Combine(AppContext.BaseDirectory, "EbookFixtures", "harbour-aes-content-marker.cb7"));
        var options = new ReaderOptions { DetectionMode = ReaderDetectionMode.PreferContent, OpenPassword = password };

        var failure = Assert.Throws<ArchivePasswordException>(() => reader.ReadDocument(source, "book.cbr", options));
        Assert.Equal(expectedCode, reader.ClassifyReadError(failure, "book.cbr"));
    }

    [Fact]
    public void EncryptedRarComicUsesReaderPasswordAndDistinguishesCredentialFailures() {
        string path = Path.Combine(AppContext.BaseDirectory, "EbookFixtures", "harbour-rar5-encrypted.cbr");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();

        var missing = Assert.Throws<ArchivePasswordException>(() => reader.ReadDocument(path));
        Assert.Equal(ReaderErrorCodes.PasswordRequired, reader.ClassifyReadError(missing, path));
        var invalid = Assert.Throws<ArchivePasswordException>(() =>
            reader.ReadDocument(path, new ReaderOptions { OpenPassword = "incorrect-fixture-password" }));
        Assert.Equal(ReaderErrorCodes.InvalidPassword, reader.ClassifyReadError(invalid, path));

        var result = reader.ReadDocument(path, new ReaderOptions { OpenPassword = "officeimo-fixture-comic" });
        Assert.Equal(ReaderInputKind.Comic, result.Kind);
        Assert.Contains("officeimo.reader.cbr", result.CapabilitiesUsed);
        Assert.Equal(3, result.Pages.Count);
    }

}
