using OfficeIMO.Drawing;
using OfficeIMO.Epub;
using OfficeIMO.Epub.Image;
using Xunit;

namespace OfficeIMO.Html.Tests;

public sealed class EpubEmptyImageExportContracts {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Export_RejectsAnEmptyExtractionBeforeSavingAnyImages(bool asynchronous) {
        byte[] package = OfficeIMO.Shared.Tests.EpubIntegrityFixtures.OneChapter("<p>Too long</p>");
        var document = EpubDocument.Load(new MemoryStream(package), new EpubLoadOptions { MaxTotalTextCharacters = 1 });
        Assert.Empty(document.Chapters);
        Assert.Contains(document.Diagnostics, diagnostic => diagnostic.Code == "epub.chapter.text-total-limit");
        var options = new EpubImageExportOptions { LossPolicy = OfficeLossPolicy.Fail };
        string folder = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        try {
            if (asynchronous)
                await Assert.ThrowsAsync<InvalidOperationException>(() => document.SaveAsImagesAsync(folder, options));
            else
                Assert.Throws<InvalidOperationException>(() => document.SaveAsImages(folder, options));
            Assert.Empty(Directory.GetFiles(folder));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }
}
