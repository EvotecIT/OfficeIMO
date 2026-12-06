using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_SuccessiveDeletionsOfASingleCellDimensionDropItOnce() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").Cell(1, 1).Value("Only");
            using var document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                worksheet.SheetDimension = new SheetDimension { Reference = "A1" };
            });
            ExcelSheet sheet = document["Data"];

            sheet.DeleteRows(1);
            sheet.DeleteRows(1);

            using var snapshot = SdkPackageSnapshot.Open(document);
            Assert.Empty(snapshot.Worksheet("Data").Worksheet.Descendants<Cell>());
        }
    }
}
