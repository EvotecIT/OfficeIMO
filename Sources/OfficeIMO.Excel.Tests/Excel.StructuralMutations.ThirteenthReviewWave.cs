using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ColumnDeletion_VisitsRowsAfterRemovingAnEmptyRow() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Remove");
            sheet.Cell(2, 2).SetValue("Shift");

            sheet.DeleteColumnsTransactional(1);

            Assert.Equal("Shift", sheet.Cell(2, 1).GetValue<string>());
            Assert.True(sheet.Cell(2, 2).GetValue().IsBlank);
        }

        [Theory]
        [InlineData("Data!Other!A1")]
        [InlineData("'Unclosed!A1")]
        [InlineData("Data Name!A1")]
        [InlineData("[Book.xlsx]!A1")]
        public void Test_ReferenceSyntax_RejectsMalformedQualifiers(string text) {
            Assert.False(ExcelReference.TryParse(text, out _));
            Assert.Throws<FormatException>(() => ExcelReference.Parse(text));
        }

        [Fact]
        public void Test_AutoFilterState_AppliesDefaultCellColorMode() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").Cell(1, 1).SetValue("Value");
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package =>
                package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(new AutoFilter(
                    new FilterColumn(new ColorFilter { FormatId = 0U }) { ColumnId = 0U }) {
                    Reference = "A1:A2"
                }));
            ExcelSheet sheet = document.GetSheet("Data");

            ExcelAutoFilterColumnInfo criterion = Assert.Single(Assert.Single(sheet.GetAutoFilters()).Columns);

            Assert.Equal(ExcelAutoFilterCriteriaKind.Color, criterion.Kind);
            Assert.Equal(true, criterion.CellColor);
        }

        [Fact]
        public void Test_RangeTransfer_BoundsCopiedImagesButMovesWithoutReadingPayloads() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            byte[] imageBytes = new byte[256_000];
            imageBytes[0] = 0x89;
            imageBytes[1] = 0x50;
            imageBytes[2] = 0x4E;
            imageBytes[3] = 0x47;
            sheet.AddImage(1, 1, imageBytes, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(8),
                Height = OfficeIMO.OfficeLength.Pixels(8)
            });
            var options = new ExcelMutationPlanOptions { MaximumSnapshotCharacters = 128_000 };

            InvalidOperationException copy = Assert.Throws<InvalidOperationException>(() =>
                sheet.Range("A1").CopyTo("B1", options));

            Assert.Contains("MaximumSnapshotCharacters", copy.Message, StringComparison.Ordinal);
            sheet.Range("A1").MoveTo("B1", options);
            ExcelImage moved = Assert.Single(sheet.Images);
            Assert.Equal(1, moved.RowIndex);
            Assert.Equal(2, moved.ColumnIndex);
        }

        [Fact]
        public void Test_ColumnPlanning_ChargesConnectionsAndVmlElementsToScanBudget() {
            var options = new ExcelMutationPlanOptions { MaximumScannedElements = 128 };
            using (var source = ExcelDocument.Create(new MemoryStream())) {
                source.AddSheet("Data");
                using (ExcelDocument connectionDocument = LoadWithCellBackedConnection(source, "Data", "A1")) {
                    LoadThemeAndStylesheetRoots(connectionDocument);
                    Assert.NotNull(connectionDocument.GetSheet("Data").PlanInsertColumns(2, options: options));
                }

                using ExcelDocument largeConnectionDocument = LoadWithCellBackedConnection(source, "Data", "A1", extraParameters: 256);
                ExcelSheet sheet = largeConnectionDocument.GetSheet("Data");
                LoadThemeAndStylesheetRoots(largeConnectionDocument);

                InvalidOperationException connectionBudget = Assert.Throws<InvalidOperationException>(() =>
                    sheet.PlanInsertColumns(2, options: options));

                Assert.Contains("MaximumScannedElements", connectionBudget.Message, StringComparison.Ordinal);
            }

            using (var source = ExcelDocument.Create(new MemoryStream())) {
                ExcelSheet sourceSheet = source.AddSheet("Data");
                sourceSheet.SetComment(1, 1, "Comment", "Author");
                LoadThemeAndStylesheetRoots(source);
                Assert.NotNull(sourceSheet.PlanInsertColumns(2, options: options));
                using ExcelDocument vmlDocument = SdkPackageSnapshot.EditAndLoad(source, package => {
                    VmlDrawingPart vmlPart = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().VmlDrawingParts);
                    XDocument markup;
                    using (Stream stream = vmlPart.GetStream(FileMode.Open, FileAccess.Read)) {
                        markup = XDocument.Load(stream);
                    }
                    XNamespace vml = "urn:schemas-microsoft-com:vml";
                    XNamespace excel = "urn:schemas-microsoft-com:office:excel";
                    for (int index = 0; index < 128; index++) {
                        markup.Root!.Add(new XElement(vml + "shape",
                            new XElement(excel + "ClientData",
                                new XAttribute("ObjectType", "Note"))));
                    }
                    using (Stream target = vmlPart.GetStream(FileMode.Create, FileAccess.Write)) {
                        markup.Save(target);
                    }
                });
                ExcelSheet sheet = vmlDocument.GetSheet("Data");
                LoadThemeAndStylesheetRoots(vmlDocument);

                InvalidOperationException vmlBudget = Assert.Throws<InvalidOperationException>(() =>
                    sheet.PlanInsertColumns(2, options: options));

                Assert.Contains("MaximumScannedElements", vmlBudget.Message, StringComparison.Ordinal);
            }
        }
    }
}
