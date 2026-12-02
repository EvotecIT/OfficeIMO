using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_SetColumnWidths_PublishesDefinitionsThenKeepsLaterEditsVisible() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Widths");
            sheet.SetColumnWidths(new Dictionary<int, ExcelColumnWidth> {
                [2] = ExcelColumnWidth.Characters(19),
                [1] = ExcelColumnWidth.Characters(400)
            });

            IReadOnlyList<ExcelColumnInfo> before = sheet.GetColumnDefinitions();
            Assert.Equal(new[] { 1, 2 }, before.Select(column => column.StartIndex));
            Assert.Equal(255D, before[0].Width?.CharacterCount);
            Assert.True(before[0].CustomWidth);

            sheet.SetColumnHidden(1, true);
            Assert.True(sheet.GetColumnDefinitions()[0].Hidden);
            Assert.False(before[0].Hidden);

            ExcelSheet rawSheet = document.AddSheet("External");
            rawSheet.SetColumnWidths(new Dictionary<int, ExcelColumnWidth> { [1] = ExcelColumnWidth.Characters(13) });
            using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Sheet entry = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(item => item.Name?.Value == "External");
                var rawWorksheet = ((WorksheetPart)workbookPart.GetPartById(entry.Id!.Value!)).Worksheet;
                rawWorksheet.GetFirstChild<Columns>()!.GetFirstChild<Column>()!.Width = 27;
            });
            Assert.Equal(27D, Assert.Single(edited["External"].GetColumnDefinitions()).Width?.CharacterCount);
        }

        [Theory]
        [InlineData(12D)]
        [InlineData(0D)]
        public void Test_SetColumnWidth_SplitsRangeWithoutChangingNeighborWidthsOrFitMetadata(double width) {
            string filePath = Path.Combine(_directoryWithFiles, "ColumnWidths.SingleRange." + width + ".xlsx");
            using (var source = ExcelDocument.Create(filePath)) {
                source.AddSheet("Data").Cell(1, 2).SetValue("A label that must grow beyond twelve characters when fitted");
                using var document = SdkPackageSnapshot.EditAndLoad(source, package => {
                    package.WorkbookPart!.WorksheetParts.Single().Worksheet.InsertAt(new Columns(new Column {
                        Min = 1, Max = 3, Width = 30D, CustomWidth = true, BestFit = true,
                        Hidden = true, OutlineLevel = 2
                    }), 0);
                });
                var sheet = document.Sheets[0];
                sheet.SetColumnWidth(2, ExcelColumnWidth.Characters(width));
                using var snapshot = SdkPackageSnapshot.Open(document);
                var columns = snapshot.Worksheet("Data").Worksheet.GetFirstChild<Columns>()!.Elements<Column>().ToArray();
                Assert.Equal(new uint[] { 1, 2, 3 }, columns.Select(column => column.Min!.Value));
                Assert.Equal(new double?[] { 30D, width > 0D ? width : null, 30D }, columns.Select(column => column.Width?.Value));
                Assert.True(columns[0].BestFit!.Value && columns[2].BestFit!.Value);
                Assert.NotEqual(true, columns[1].BestFit?.Value);
                Assert.All(columns, column => {
                    Assert.True(column.Hidden!.Value);
                    Assert.Equal((byte)2, column.OutlineLevel!.Value);
                });
                document.Save(filePath);
            }
            using var reopened = ExcelDocument.Load(filePath);
            reopened.Sheets[0].AutoFitColumnsFor(new[] { 2 });
            var saved = reopened.Sheets[0].GetColumnDefinitions().ToArray();
            Assert.Equal(30D, (saved[0].Width?.CharacterCount));
            Assert.True((saved[1].Width?.CharacterCount) > 12D);
            Assert.Equal(30D, (saved[2].Width?.CharacterCount));
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(false, true)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void Test_ManualColumnWidths_DoNotPreventAutoFitAfterReopening(bool batch, bool previouslyFitted) {
            string filePath = Path.Combine(_directoryWithFiles, "ColumnWidths.Refit." + batch + "." + previouslyFitted + ".xlsx");
            const string label = "A long label whose content needs more than twelve characters of column width";
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).SetValue(label);
                if (previouslyFitted) sheet.AutoFitColumns();
                if (batch) sheet.SetColumnWidths(new Dictionary<int, ExcelColumnWidth> { [1] = ExcelColumnWidth.Characters(12D) });
                else sheet.SetColumnWidth(1, ExcelColumnWidth.Characters(12D));
                document.Save();
            }
            using (var document = ExcelDocument.Load(filePath)) {
                var sheet = document.Sheets[0];
                Assert.Equal(12D, Assert.Single(sheet.GetColumnDefinitions()).Width?.CharacterCount);
                sheet.AutoFitColumnsFor(new[] { 1 });
                Assert.True(Assert.Single(sheet.GetColumnDefinitions()).Width?.CharacterCount > 12D);
                document.Save();
            }
            using var reopened = ExcelDocument.Load(filePath);
            Assert.Equal(label, reopened.Sheets[0].Cell(1, 1).GetValue<string>());
            Assert.True(Assert.Single(reopened.Sheets[0].GetColumnDefinitions()).Width?.CharacterCount > 12D);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_SetColumnWidths_WritesThePartAtTheDocumentSaveAndPreservesColumnMetadata(bool withRange) {
            string filePath = Path.Combine(_directoryWithFiles, "ColumnWidths.Batch." + withRange + ".xlsx");
            using (var source = ExcelDocument.Create(filePath)) {
                var sourceSheet = source.AddSheet("Data");
                for (int column = 1; column <= 64; column++) sourceSheet.Cell(1, column).SetValue("Cell " + column);
                sourceSheet.AutoFitColumns();
                // Include an authored range alongside the singleton definitions created by auto-fit.
                using var document = SdkPackageSnapshot.EditAndLoad(source, package => {
                    if (withRange) package.WorkbookPart!.WorksheetParts.Single().Worksheet.GetFirstChild<Columns>()!.Append(new Column {
                        Min = 65, Max = 68, Width = 10D, CustomWidth = true,
                        Hidden = true, OutlineLevel = 2, Collapsed = true
                    });
                });
                var sheet = document.Sheets[0];
                var widths = Enumerable.Range(1, 64).ToDictionary(column => column, column => ExcelColumnWidth.Characters(12D + column / 10D));
                if (withRange) widths.Add(66, ExcelColumnWidth.Characters(25D));
                sheet.SetColumnWidths(widths);
                if (withRange) {
                    ExcelColumnInfo selected = sheet.GetColumnDefinitions().Single(column => column.StartIndex == 66);
                    Assert.Equal(25D, (selected.Width?.CharacterCount));
                    Assert.True(selected.Hidden && selected.Collapsed);
                    Assert.Equal((byte)2, selected.OutlineLevel);
                    Assert.Equal(10D, (sheet.GetColumnDefinitions().Single(column => column.StartIndex == 65).Width?.CharacterCount));
                    Assert.Equal(10D, (sheet.GetColumnDefinitions().Single(column => column.StartIndex == 67).Width?.CharacterCount));
                }
                document.Save(filePath);
            }
            using var reopened = ExcelDocument.Load(filePath);
            Assert.Equal("Cell 64", reopened.Sheets[0].Cell(1, 64).GetValue<string>());
            Assert.Equal(18.4D, (reopened.Sheets[0].GetColumnDefinitions().Single(column => column.StartIndex == 64).Width?.CharacterCount));
        }

        [Theory]
        [InlineData(0, 12D)]
        [InlineData(16385, 12D)]
        [InlineData(2, 0D)]
        [InlineData(2, double.NaN)]
        [InlineData(2, double.PositiveInfinity)]
        public void Test_SetColumnWidths_ValidatesTheWholeBatchBeforeChangingWidths(int invalidIndex, double invalidWidth) {
            using var document = ExcelDocument.Create(Path.Combine(_directoryWithFiles, "ColumnWidths.Invalid.xlsx"));
            var sheet = document.AddSheet("Data");
            sheet.SetColumnWidth(1, ExcelColumnWidth.Characters(20D));
            Assert.Throws<ArgumentOutOfRangeException>(() => sheet.SetColumnWidths(new Dictionary<int, ExcelColumnWidth> {
                [1] = ExcelColumnWidth.Characters(30D), [invalidIndex] = ExcelColumnWidth.Characters(invalidWidth)
            }));
            Assert.Equal(20D, Assert.Single(sheet.GetColumnDefinitions()).Width?.CharacterCount);
        }
    }
}
