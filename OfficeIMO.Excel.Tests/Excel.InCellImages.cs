using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private static readonly byte[] TinyPng = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=");

        [Fact]
        public void Test_InCellImage_RoundTripsAndFollowsStructuralEdits() {
            using var stream = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Images");
                sheet.SetInCellImage(2, 2, TinyPng, altText: "Status badge");

                sheet.InsertRows(2);
                sheet.InsertColumns(2);

                ExcelInCellImage image = Assert.Single(sheet.GetInCellImages());
                Assert.Equal("C3", image.CellReference);
                Assert.Equal("Status badge", image.AltText);
                Assert.Equal(TinyPng, image.Bytes);
                document.Save(stream, new ExcelSaveOptions { ValidateOpenXml = true });
            }

            stream.Position = 0;
            using var loaded = ExcelDocument.Load(stream);
            Assert.True(loaded.IsPackageDeferred);
            ExcelInCellImage roundTripped = Assert.Single(loaded.Sheets[0].GetInCellImages());
            Assert.True(loaded.IsPackageDeferred);
            Assert.Empty(loaded.DeferredPackageOpenings);
            Assert.Equal("C3", roundTripped.CellReference);
            Assert.Equal("image/png", roundTripped.ContentType);
            Assert.Equal(TinyPng, roundTripped.Bytes);
            Assert.Empty(loaded.ValidateOpenXml());
        }

        [Fact]
        public void Test_InCellImage_CopyMoveAndRemovePreserveNativeValue() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Images");
            sheet.SetInCellImage(1, 1, TinyPng, altText: "Logo");

            sheet.Range("A1").CopyTo("B2");
            Assert.Equal(new[] { "A1", "B2" }, sheet.GetInCellImages().Select(image => image.CellReference));

            sheet.Range("B2").MoveTo("C3");
            Assert.Equal(new[] { "A1", "C3" }, sheet.GetInCellImages().Select(image => image.CellReference));
            Assert.True(sheet.RemoveInCellImage(3, 3));
            Assert.False(sheet.RemoveInCellImage(3, 3));
            Assert.Equal("A1", Assert.Single(sheet.GetInCellImages()).CellReference);
        }

        [Fact]
        public void Test_InCellImage_FollowsSortAndSurvivesFilterAndResizeMetadata() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Images");
            sheet.Cell(1, 1).SetValue("Key");
            sheet.Cell(1, 2).SetValue("Image");
            sheet.Cell(2, 1).SetValue("Zulu");
            sheet.Cell(3, 1).SetValue("Alpha");
            sheet.SetInCellImage(2, 2, TinyPng, altText: "Sorted badge");
            sheet.Range("A1:B3").AutoFilter();
            sheet.SetColumnWidth(2, ExcelColumnWidth.Characters(24D));

            sheet.Range("A1:B3").SortByColumn(1, ascending: true, hasHeader: true);

            ExcelInCellImage image = Assert.Single(sheet.GetInCellImages());
            Assert.Equal("B3", image.CellReference);
            Assert.Equal("Sorted badge", image.AltText);
            Assert.NotEmpty(sheet.GetAutoFilters());
        }

        [Fact]
        public void Test_InCellImage_ReplacesAndRemovesInlineStringPayload() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Images");
            sheet.Cell(1, 1).SetValue("Old value");
            ExcelGridCell cell = Assert.Single(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()));
            cell.ValueText = null;
            cell.ValueType = ExcelCellValueType.InlineString;
            cell.InlineString = ExcelGridMarkup.Parse(new InlineString(new Text("Old value")).OuterXml);

            sheet.SetInCellImage(1, 1, TinyPng, altText: "Replacement");

            Assert.True(cell.InlineString.IsNone);
            Assert.Equal("#VALUE!", cell.ValueText!);
            Assert.Single(sheet.GetInCellImages());

            Assert.True(sheet.RemoveInCellImage(1, 1));
            Assert.True(cell.InlineString.IsNone);
            Assert.Null(cell.ValueText);
            Assert.Empty(document.ValidateOpenXml());
        }
    }
}
