using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public sealed class OpenDocumentImageOwnershipTests {
    [Theory]
    [InlineData("page")]
    [InlineData("master")]
    [InlineData("shape")]
    [InlineData("writer")]
    [InlineData("impress")]
    public void EmbeddingSnapshotsCallerBytesForClonedAndDeduplicatedImages(string consumer) {
        byte[] expected = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        byte[] caller = (byte[])expected.Clone(); OdfDocument document;
        var bounds = new OfficeRect(OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(10), OfficeLength.Points(10));
        if (consumer == "writer") {
            var writer = OdtDocument.Create(); writer.AddParagraph().AddImage(caller, bounds.Width, bounds.Height, new OdtImageOptions { FileName = "pixel.png" }); document = writer;
        } else if (consumer == "impress") {
            var presentation = OdpDocument.Create(); presentation.AddSlide().AddImage(caller, bounds, new OdfImageOptions { FileName = "pixel.png" }); document = presentation;
        } else {
            var drawing = OdgDocument.Create(); var page = drawing.AddPage();
            if (consumer == "page") page.Background.Bitmap(caller);
            else if (consumer == "master") page.MasterBackground.Bitmap(caller);
            else page.Shapes.AddImage(caller, bounds, new OdfImageOptions { FileName = "pixel.png" });
            var clone = drawing.DuplicatePage(0);
            if (consumer == "page") clone.Background.Bitmap(caller);
            document = drawing;
        }
        string path = Assert.Single(document.PackageEntries, entry => entry.StartsWith("Pictures/", StringComparison.Ordinal));
        Array.Clear(caller, 0, caller.Length);
        Assert.Equal(expected, document.GetPackageEntryBytes(path));
        byte[] returned = document.GetPackageEntryBytes(path); Array.Clear(returned, 0, returned.Length);
        Assert.Equal(expected, document.GetPackageEntryBytes(path));
        using var stream = new MemoryStream(document.ToBytes());
        var reopened = OdfDocument.Load(stream); Assert.Equal(expected, reopened.GetPackageEntryBytes(path));
    }
}
