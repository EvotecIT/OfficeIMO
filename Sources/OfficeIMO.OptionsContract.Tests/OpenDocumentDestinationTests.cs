using OfficeIMO.OpenDocument;

namespace OfficeIMO.OptionsContract.Tests;

public sealed class OpenDocumentDestinationTests {
    [Theory]
    [InlineData(".ods")]
    [InlineData(".FODP")]
    [InlineData(".otg")]
    [InlineData(".odb")]
    public async Task TextDocumentRejectsOtherKindsBeforeChangingDestination(string extension) {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + extension);
        try {
            byte[] original = [1, 2, 3];
            File.WriteAllBytes(path, original);
            Assert.Throws<NotSupportedException>(() => OdtDocument.Create(path));
            var text = OdtDocument.Create();
            Assert.Throws<NotSupportedException>(() => text.Save(path));
            Assert.Throws<NotSupportedException>(() => text.SaveCopy(path));
            await Assert.ThrowsAsync<NotSupportedException>(() => text.SaveAsync(path));
            await Assert.ThrowsAsync<NotSupportedException>(() => text.SaveCopyAsync(path));
            Assert.Equal(original, File.ReadAllBytes(path));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void FlatSpreadsheetRemainsASpreadsheetAfterSavingToItsAssociatedPath() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".fods");
        try {
            var sheet = OdsDocument.Create(path);
            sheet.Save();
            Assert.IsType<OdsDocument>(OdfDocument.Load(path));
            Assert.Throws<NotSupportedException>(() => OdpDocument.Create(path));
            Assert.Throws<NotSupportedException>(() => OdgDocument.Create(path));
        } finally {
            File.Delete(path);
        }
    }
}
