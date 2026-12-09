using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ExcelLoad_CustomOpenSettingsAreApplied() {
            var filePath = Path.Combine(_directoryWithFiles, "ExcelCustomOpenSettings.xlsx");
            if (File.Exists(filePath)) File.Delete(filePath);

            using (var document = ExcelDocument.Create(filePath)) {
                document.Save();
            }

            var settings = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2016
            };

            using (var document = ExcelDocument.Load(filePath, new ExcelLoadOptions { PackageOptions = settings })) {
                OfficeIMO.Excel.OpenXml.ExcelPackage package = OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(document).Package!;
                Assert.Equal(OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts, package.CompatibilityMode);
                Assert.Equal(OfficeOpenXmlFileFormatVersion.Office2016, package.CompatibilityTarget);
            }

            File.Delete(filePath);
        }

        [Fact]
        public async Task Test_ExcelLoadAsync_CustomOpenSettingsAreApplied() {
            var filePath = Path.Combine(_directoryWithFiles, "ExcelCustomOpenSettingsAsync.xlsx");
            if (File.Exists(filePath)) File.Delete(filePath);

            using (var document = ExcelDocument.Create(filePath)) {
                document.Save();
            }

            var settings = new OfficeOpenXmlPackageOptions {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts,
                MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2007
            };

            await using (var document = await ExcelDocument.LoadAsync(filePath, new ExcelLoadOptions { PackageOptions = settings })) {
                OfficeIMO.Excel.OpenXml.ExcelPackage package = OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(document).Package!;
                Assert.Equal(OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts, package.CompatibilityMode);
                Assert.Equal(OfficeOpenXmlFileFormatVersion.Office2007, package.CompatibilityTarget);
            }

            File.Delete(filePath);
        }
    }
}
