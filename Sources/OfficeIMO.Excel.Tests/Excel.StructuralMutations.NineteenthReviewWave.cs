using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using Rich = DocumentFormat.OpenXml.Office2019.Excel.RichData;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private static readonly byte[] TinyGif = Convert.FromBase64String(
            "R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=");

        [Fact]
        public void Test_AutoFilterCriteria_PreserveEquivalentImportedRangeState() {
            using var created = ExcelDocument.Create();
            created.AddSheet("Data").Range("A1:C10").AutoFilter().Column(0).Blanks();
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data",
                worksheet => Assert.Single(worksheet.Elements<AutoFilter>()).Reference = "$A$1:$C$10");
            ExcelSheet sheet = document.GetSheet("Data");

            sheet.Range("A1:C10").AutoFilter().Column(1).Blanks();

            ExcelAutoFilterInfo state = Assert.Single(sheet.GetAutoFilters());
            Assert.Equal("$A$1:$C$10", state.Range);
            Assert.Equal(new uint[] { 0U, 1U }, state.Columns.Select(column => column.ColumnOffset).ToArray());
        }

        [Fact]
        public void Test_TableSchema_NormalizesDisplayAliasWhenStableNameMatchesTarget() {
            using var created = ExcelDocument.Create();
            ExcelSheet source = created.AddSheet("Data");
            source.Cell(1, 1).SetValue("Amount");
            source.Cell(2, 1).SetValue(10);
            source.AddTable("A1:A2", true, "Internal", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", worksheet => {
                Table authored = Assert.Single(worksheet.WorksheetPart!.TableDefinitionParts).Table!;
                authored.DisplayName = "Sales";
                authored.Save();
            });
            ExcelSheet sheet = document.GetSheet("Data");
            sheet.Cell(1, 3).SetFormula("SUM(Sales[Amount])");

            Assert.Equal("Internal", sheet.RenameTable("Sales", "Internal"));

            Table table = Assert.Single(sheet.SdkWorksheetPart().TableDefinitionParts).Table!;
            Assert.Equal("Internal", table.Name!.Value);
            Assert.Equal("Internal", table.DisplayName!.Value);
            Assert.Equal("SUM(Internal[Amount])", sheet.GetFormulaText(1, 3));
        }

        [Fact]
        public void Test_InCellImage_ReplacementReusesExclusiveAssetsAndPreservesSharedCopies() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Images");
            sheet.SetInCellImage(1, 1, TinyPng, altText: "First");

            sheet.SetInCellImage(1, 1, TinyPng, altText: "Second");
            AssertRichImageGraphCounts(document, expected: 1);
            Assert.Equal("Second", Assert.Single(sheet.GetInCellImages()).AltText);

            sheet.SetInCellImage(1, 1, TinyGif, "image/gif", "Third");
            AssertRichImageGraphCounts(document, expected: 1);
            ExcelInCellImage replacement = Assert.Single(sheet.GetInCellImages());
            Assert.Equal("image/gif", replacement.ContentType);
            Assert.Equal(TinyGif, replacement.Bytes);

            sheet.Range("A1").CopyTo("B1");
            sheet.SetInCellImage(1, 1, TinyPng, altText: "Independent");

            AssertRichImageGraphCounts(document, expected: 2);
            ExcelInCellImage[] images = sheet.GetInCellImages().OrderBy(image => image.CellReference).ToArray();
            Assert.Equal(new[] { "A1", "B1" }, images.Select(image => image.CellReference).ToArray());
            Assert.Equal("Independent", images[0].AltText);
            Assert.Equal("Third", images[1].AltText);
            Assert.Equal(TinyGif, images[1].Bytes);

            sheet.Range("B1").CopyTo("C1");
            long aggregateBudget = TinyPng.LongLength + (2L * TinyGif.LongLength);
            ExcelInCellImage[] shared = sheet.GetInCellImages(aggregateBudget).ToArray();
            Assert.Equal(3, shared.Length);
            shared[1].Bytes[0] = 0;
            Assert.Equal(TinyGif[0], shared[2].Bytes[0]);
            Assert.Throws<InvalidOperationException>(() => sheet.GetInCellImages(aggregateBudget - 1L));
        }

        [Fact]
        public void Test_StructuralColumns_HandleImplicitRowsAndHeaderlessTables() {
            using var document = ExcelDocument.Create();
            ExcelSheet implicitRows = document.AddSheet("Implicit");
            implicitRows.Cell(2, 2).SetValue("B2");
            implicitRows.Cell(2, 3).SetValue("C2");
            ExcelGridRow implicitRow = Assert.Single(implicitRows.GetWorksheetGridIncludingPendingCells().Rows);
            _ = implicitRow.Cells();
            implicitRow.RowIndex = null;

            implicitRows.DeleteColumnsTransactional(1);

            Assert.Null(implicitRow.RowIndex);
            Assert.Equal(new[] { "A2", "B2" }, implicitRow.Cells().Select(cell => cell.Reference).ToArray());

            ExcelSheet headerless = document.AddSheet("Headerless");
            headerless.Cell(1, 1).SetValue("Alpha");
            headerless.Cell(1, 2).SetValue("Beta");
            headerless.Cell(2, 1).SetValue("Gamma");
            headerless.Cell(2, 2).SetValue("Delta");
            headerless.AddTable("A1:B2", false, "Data", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);

            headerless.InsertColumnsTransactional(2);

            var firstRow = headerless.GetOrCreateSheetData().Rows[0].Cells();
            Assert.Equal(new[] { "A1", "C1" }, firstRow.Select(cell => cell.Reference).ToArray());
            Assert.True(headerless.TryGetCellValueSnapshot(1, 1, out ExcelNativeCellValueInfo? alpha));
            Assert.True(headerless.TryGetCellValueSnapshot(1, 3, out ExcelNativeCellValueInfo? beta));
            Assert.Equal("Alpha", alpha!.Text);
            Assert.Equal("Beta", beta!.Text);
            Table resized = Assert.Single(headerless.SdkWorksheetPart().TableDefinitionParts).Table!;
            Assert.Equal(0U, resized.HeaderRowCount!.Value);
            Assert.Equal(3, resized.TableColumns!.Elements<TableColumn>().Count());
        }

        private static void AssertRichImageGraphCounts(ExcelDocument document, int expected) {
            using var snapshot = SdkPackageSnapshot.Open(document);
            WorkbookPart workbookPart = snapshot.WorkbookPart;
            Assert.Equal(expected, workbookPart.RdRichValueParts.Single().RichValueData!
                .Elements<Rich.RichValue>().Count());
            Assert.Equal(expected, workbookPart.CellMetadataPart!.Metadata!
                .GetFirstChild<ValueMetadata>()!.Elements<MetadataBlock>().Count());
            ExtendedPart relationships = workbookPart.Parts.Select(pair => pair.OpenXmlPart)
                .OfType<ExtendedPart>()
                .Single(part => part.RelationshipType.EndsWith("/richValueRel", StringComparison.Ordinal));
            Assert.Equal(expected, relationships.Parts.Count());
        }
    }
}
