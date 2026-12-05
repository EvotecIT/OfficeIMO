using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private const string RecordedAutoFitWideText = "Wide text";

        // AutoFit on a workbook that has not opened its package measures the recorded values in the cell buffer;
        // the widths must match the ones measured from the worksheet's cells.
        [Fact]
        public void AutoFit_RecordedCellsInStyledRowMatchTheWorksheetWidth() {
            byte[] template = CreateRecordedAutoFitTemplate(richSharedString: false);

            Assert.Equal(AutoFitRecordedColumnWidth(template, fromWorksheet: true), AutoFitRecordedColumnWidth(template, fromWorksheet: false), 6);
        }

        [Fact]
        public void AutoFit_RecordedTextMatchingRichSharedStringMatchesTheWorksheetWidth() {
            byte[] template = CreateRecordedAutoFitTemplate(richSharedString: true);

            Assert.Equal(AutoFitRecordedColumnWidth(template, fromWorksheet: true), AutoFitRecordedColumnWidth(template, fromWorksheet: false), 6);
        }

        private static double AutoFitRecordedColumnWidth(byte[] template, bool fromWorksheet) {
            using var document = ExcelDocument.Load(new MemoryStream(template));
            if (fromWorksheet) document.OpenDeferredPackage("worksheet autofit");
            ExcelSheet sheet = document["Data"];
            for (int row = 1; row <= 200; row++) {
                sheet.Cell(row, 1).Value(row == 2 ? RecordedAutoFitWideText : "x");
            }

            if (fromWorksheet) {
                sheet.MaterializePendingDirectCellValues();
                Assert.False(document.HasPendingDirectCellValues);
            } else {
                Assert.True(document.IsPackageDeferred);
            }

            sheet.AutoFitColumn(1);
            using var output = SpreadsheetDocument.Open(new MemoryStream(document.ToBytes()), false);
            WorkbookPart workbook = output.WorkbookPart!;
            string id = workbook.Workbook.Sheets!.Elements<Sheet>().Single(item => item.Name!.Value == "Data").Id!.Value!;
            return ((WorksheetPart)workbook.GetPartById(id)).Worksheet.GetFirstChild<Columns>()!
                .Elements<Column>().Single(column => column.Min!.Value <= 1U && column.Max!.Value >= 1U).Width!.Value;
        }

        // Row 2 of "Data" is empty. Either it carries a 36 pt row style, or the shared string table already holds the
        // wide text as a 36 pt run, used by another sheet.
        private static byte[] CreateRecordedAutoFitTemplate(bool richSharedString) {
            using var stream = new MemoryStream();
            using (var package = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook)) {
                WorkbookPart workbookPart = package.AddWorkbookPart();
                workbookPart.Workbook = new Workbook(new Sheets(
                    new Sheet { Name = "Data", SheetId = 1U, Id = "rId1" },
                    new Sheet { Name = "Other", SheetId = 2U, Id = "rId2" }));
                WorkbookStylesPart styles = workbookPart.AddNewPart<WorkbookStylesPart>();
                styles.Stylesheet = new Stylesheet(
                    new Fonts(
                        new Font(new FontSize { Val = 11D }, new FontName { Val = "Calibri" }),
                        new Font(new FontSize { Val = 36D }, new FontName { Val = "Calibri" })) { Count = 2U },
                    new Fills(new Fill(new PatternFill { PatternType = PatternValues.None })) { Count = 1U },
                    new Borders(new Border()) { Count = 1U },
                    new CellStyleFormats(new CellFormat()) { Count = 1U },
                    new CellFormats(
                        new CellFormat(),
                        new CellFormat { FontId = 1U, ApplyFont = true }) { Count = 2U });
                SharedStringTablePart sharedStrings = workbookPart.AddNewPart<SharedStringTablePart>();
                sharedStrings.SharedStringTable = new SharedStringTable(richSharedString
                    ? new SharedStringItem(new Run(
                        new RunProperties(new FontSize { Val = 36D }, new RunFont { Val = "Calibri" }),
                        new Text(RecordedAutoFitWideText)))
                    : new SharedStringItem(new Text("other"))) { Count = 1U, UniqueCount = 1U };

                WorksheetPart data = workbookPart.AddNewPart<WorksheetPart>("rId1");
                data.Worksheet = new Worksheet(new SheetData(richSharedString
                    ? new Row { RowIndex = 2U }
                    : new Row { RowIndex = 2U, StyleIndex = 1U, CustomFormat = true }));
                WorksheetPart other = workbookPart.AddNewPart<WorksheetPart>("rId2");
                other.Worksheet = new Worksheet(new SheetData(
                    new Row(new Cell { CellReference = "A1", DataType = CellValues.SharedString, CellValue = new CellValue("0") }) { RowIndex = 1U }));
            }

            return stream.ToArray();
        }
    }
}
