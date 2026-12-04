using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfTaggedOutputDefaultsTests {
    [Fact]
    public void TaggedOutputWithoutAPdfUaProfileWritesLanguageMetadataAndWindowTitle() {
        var options = new PdfCreateOptions().EnableTaggedPdfCatalogMarkers();

        PdfReadDocument read = PdfReadDocument.Open(CreateDocument(options).ToBytes());

        Assert.Equal("en-US", read.CatalogLanguage);
        Assert.NotNull(read.XmpMetadata);
        Assert.True(read.ViewerPreferences?.GetBoolean("DisplayDocTitle"));
    }

    [Fact]
    public void TaggedOutputKeepsAnExplicitLanguageAndDisplayDocTitleChoice() {
        var options = new PdfCreateOptions().EnableTaggedPdfCatalogMarkers().SetLanguage("pl-PL")
            .SetViewerPreferences(new PdfViewerPreferencesOptions { DisplayDocTitle = false });

        PdfReadDocument read = PdfReadDocument.Open(CreateDocument(options).ToBytes());

        Assert.Equal("pl-PL", read.CatalogLanguage);
        Assert.False(read.ViewerPreferences?.GetBoolean("DisplayDocTitle"));
    }

    [Fact]
    public void UntaggedOutputAddsNoCatalogLanguageOrMetadata() {
        PdfReadDocument read = PdfReadDocument.Open(CreateDocument(new PdfCreateOptions()).ToBytes());

        Assert.Null(read.CatalogLanguage);
        Assert.Null(read.XmpMetadata);
        Assert.Null(read.ViewerPreferences?.GetBoolean("DisplayDocTitle"));
    }

    private static PdfDocument CreateDocument(PdfCreateOptions options) {
        PdfDocument document = PdfDocument.Create(options);
        document.AddParagraph("Tagged paragraph");
        document.Meta(title: "Tagged defaults");
        return document;
    }
}
