using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_WordLoad_CustomOpenSettingsAreApplied() {
            var filePath = Path.Combine(_directoryWithFiles, "WordCustomOpenSettings.docx");
            if (File.Exists(filePath)) File.Delete(filePath);

            using (var document = WordDocument.Create(filePath)) {
                document.AddParagraph("Custom settings");
                document.Save();
            }

            var settings = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2010
            };

            using (var document = WordDocument.Load(filePath, new WordLoadOptions { PackageOptions = settings })) {
                OfficeOpenXmlPackageOptions? applied = document._loadState?.PackageOptions;
                Assert.NotNull(applied);
                Assert.Equal(OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts, applied!.MarkupCompatibilityMode);
                Assert.Equal(OfficeOpenXmlFileFormatVersion.Office2010, applied.MarkupCompatibilityTargetVersion);
            }

            File.Delete(filePath);
        }

        [Fact]
        public async Task Test_WordLoadAsync_CustomOpenSettingsAreApplied() {
            var filePath = Path.Combine(_directoryWithFiles, "WordCustomOpenSettingsAsync.docx");
            if (File.Exists(filePath)) File.Delete(filePath);

            using (var document = WordDocument.Create(filePath)) {
                document.AddParagraph("Custom settings async");
                document.Save();
            }

            var settings = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2013
            };

            await using (var document = await WordDocument.LoadAsync(filePath, new WordLoadOptions { PackageOptions = settings }, cancellationToken: CancellationToken.None)) {
                OfficeOpenXmlPackageOptions? applied = document._loadState?.PackageOptions;
                Assert.NotNull(applied);
                Assert.Equal(OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts, applied!.MarkupCompatibilityMode);
                Assert.Equal(OfficeOpenXmlFileFormatVersion.Office2013, applied.MarkupCompatibilityTargetVersion);
            }

            File.Delete(filePath);
        }
    }
}
