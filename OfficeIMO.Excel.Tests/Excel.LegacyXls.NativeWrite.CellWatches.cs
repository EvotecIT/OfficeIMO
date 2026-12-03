using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void LegacyXls_NativeSave_WritesCellWatches() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument created = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = created.AddSheet("CellWatches");
                    sheet.Cell(3, 3).SetValue("Watched");

                    using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, sheet.Name, (workbookPart, worksheet) => {
                        worksheet.Append(new CellWatches(
                            new CellWatch { CellReference = "C3" }));
                    });

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet worksheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsCellWatch cellWatch = Assert.Single(worksheet.CellWatches);
                Assert.Equal("C3", cellWatch.CellReference);
                Assert.Equal(3, cellWatch.Row);
                Assert.Equal(3, cellWatch.Column);

                CellWatch projectedCellWatch = result.Document.Sheets.Single()
                    .SdkWorksheetPart().Worksheet
                    .Elements<CellWatches>()
                    .Single()
                    .Elements<CellWatch>()
                    .Single();
                Assert.Equal("C3", projectedCellWatch.CellReference!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }
    }
}
