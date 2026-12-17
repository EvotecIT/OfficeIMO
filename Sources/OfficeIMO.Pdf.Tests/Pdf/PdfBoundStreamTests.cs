using Xunit;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfBoundStreamTests {
    [Fact]
    public async Task APathReplacesTheStreamBindingOnlyAfterACompletedSave() {
        using var output = new MemoryStream();
        using var document = PdfDocument.Create(output);
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pdf");
        try {
            document.AddParagraph("First");
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                document.SaveAsync(path, cancellationToken: new CancellationToken(true)));
            document.Save();
            Assert.True(output.Length > 0);
            await document.SaveAsync(path);
            output.SetLength(0);
            File.Delete(path);
            document.Save();
            Assert.Equal(0, output.Length);
            using var saved = PdfPigDocument.Open(path);
            Assert.Equal(1, saved.NumberOfPages);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public async Task RepeatedBoundSavesReplaceThePdfWithoutTakingOwnership() {
        using var output = new MemoryStream();
        output.SetLength(500_000);
        using (var document = PdfDocument.Create(output)) {
            document.AddParagraph("First");
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                document.SaveAsync(cancellationToken: new CancellationToken(true)));
            Assert.Equal(500_000, output.Length);
            document.Save();
            using (var first = PdfPigDocument.Open(output.ToArray())) {
                Assert.Contains("First", first.GetPage(1).Text, StringComparison.Ordinal);
            }
            document.AddParagraph("Second");
            using var copy = new MemoryStream();
            document.Save(copy);
            copy.SetLength(0);
            await document.SaveAsync();
            Assert.Equal(0, copy.Length);
        }
        Assert.True(output.CanWrite);
        using var saved = PdfPigDocument.Open(output.ToArray());
        Assert.Contains("Second", saved.GetPage(1).Text, StringComparison.Ordinal);
    }
}
