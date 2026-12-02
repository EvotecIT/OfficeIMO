using System.Data;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_NamedStyles_ListDoesNotMaterializeDeferredDataSet() {
            using var document = ExcelDocument.Create();
            using var source = new DataSet();
            DataTable table = source.Tables.Add("Data");
            table.Columns.Add("Amount", typeof(int));
            table.Rows.Add(2);
            table.Rows.Add(13);

            document.InsertDataSet(source);
            Assert.True(document.HasUnmaterializedDirectDataSetRows);
            _ = document.GetNamedStyles();
            Assert.True(document.HasUnmaterializedDirectDataSetRows);
        }

        [Fact]
        public void Test_NamedStyles_DefineApplyListAndRemoveCatalogEntry() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Source");
            sheet.Cell(1, 1).SetBold().SetFillColor(global::OfficeIMO.OfficeColor.Parse("D9EAF7")).SetNumberFormat("0.00");

            ExcelNamedStyleInfo defined = sheet.DefineNamedStyle("Input Value", 1, 1);
            sheet.ApplyNamedStyle("Input Value", "B2:C3");

            Assert.Equal("Input Value", defined.Name);
            Assert.Contains(document.GetNamedStyles(), style => style.Name == "Input Value");

            Stylesheet stylesheet = document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            uint expectedFormat = stylesheet.CellStyles!.Elements<CellStyle>()
                .Single(style => style.Name?.Value == "Input Value").FormatId!.Value;
            Worksheet worksheet = document.SdkSnapshot().WorkbookPart!.WorksheetParts.Single().Worksheet!;
            foreach (Cell cell in worksheet.Descendants<Cell>().Where(cell =>
                cell.CellReference?.Value is "B2" or "C2" or "B3" or "C3")) {
                CellFormat format = stylesheet.CellFormats!.Elements<CellFormat>().ElementAt((int)cell.StyleIndex!.Value);
                Assert.Equal(expectedFormat, format.FormatId!.Value);
            }

            Assert.True(document.RemoveNamedStyle("Input Value"));
            Assert.DoesNotContain(document.GetNamedStyles(), style => style.Name == "Input Value");
        }

        [Fact]
        public void Test_NamedStyles_EnforcesApplicationBudgetBeforeMutation() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.DefineNamedStyle("Input", 1, 1);

            Assert.Throws<InvalidOperationException>(() =>
                sheet.ApplyNamedStyle("Input", "A1:C3", maximumCells: 8));
            Assert.Empty(document.SdkSnapshot().WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>());
        }

        [Fact]
        public void Test_NamedStyles_RedefinitionUpdatesAlreadyAppliedCells() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Initial");
            sheet.Cell(1, 1).SetFillColor(global::OfficeIMO.OfficeColor.Parse("F4CCCC"));
            ExcelNamedStyleInfo initial = sheet.DefineNamedStyle("Input", 1, 1);
            sheet.ApplyNamedStyle("Input", "B2:B2");

            Stylesheet stylesheet = document.SdkSnapshot().WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            ExcelGridCell appliedBefore = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "B2");
            uint appliedStyleIndex = appliedBefore.StyleIndex!.Value;
            uint oldFillId = stylesheet.CellFormats!.Elements<CellFormat>()
                .ElementAt((int)appliedStyleIndex).FillId!.Value;

            sheet.Cell(1, 3).SetValue("Replacement");
            sheet.Cell(1, 3).SetFillColor(global::OfficeIMO.OfficeColor.Parse("C6EFCE"));
            ExcelNamedStyleInfo redefined = sheet.DefineNamedStyle("Input", 1, 3);
            sheet.ApplyNamedStyle("Input", "C2:C2");

            ExcelGridCell appliedAfter = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "B2");
            ExcelGridCell newlyApplied = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "C2");
            using DocumentFormat.OpenXml.Packaging.SpreadsheetDocument after = document.SdkSnapshot();
            CellFormat updatedFormat = after.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<CellFormat>()
                .ElementAt((int)appliedAfter.StyleIndex!.Value);

            Assert.Equal(initial.FormatId, redefined.FormatId);
            Assert.Equal(appliedStyleIndex, appliedAfter.StyleIndex!.Value);
            Assert.Equal(appliedAfter.StyleIndex!.Value, newlyApplied.StyleIndex!.Value);
            Assert.NotEqual(oldFillId, updatedFormat.FillId!.Value);
            Assert.Empty(document.ValidateOpenXml());
        }
    }
}
