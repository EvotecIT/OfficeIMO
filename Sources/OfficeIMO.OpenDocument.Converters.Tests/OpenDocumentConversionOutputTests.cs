using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class OpenDocumentConversionOutputTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_save_honours_the_file_conflict_and_output_limit(bool useAsync) {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-ods-" + Guid.NewGuid().ToString("N") + ".ods");
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Data").Cell(1, 1).Value("kept");
        async Task Save(ExcelOpenDocumentConversionOptions options) {
            if (useAsync) await source.SaveAsOpenDocumentAsync(path, options);
            else source.SaveAsOpenDocument(path, options);
        }
        try {
            File.WriteAllBytes(path, new byte[] { 1, 2, 3 });

            await Assert.ThrowsAnyAsync<Exception>(() => Save(new() { FileConflict = OfficeFileConflictPolicy.Fail }));
            await Assert.ThrowsAnyAsync<Exception>(() => Save(new() { MaxOutputBytes = 100 }));
            Assert.Equal(new byte[] { 1, 2, 3 }, File.ReadAllBytes(path));

            await Save(new());
            Assert.True(new FileInfo(path).Length > 100);
        } finally { File.Delete(path); }
    }
}
