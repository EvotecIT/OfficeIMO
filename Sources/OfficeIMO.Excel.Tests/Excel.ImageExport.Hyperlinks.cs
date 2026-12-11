using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public class ExcelImageExportHyperlinkTests {
        [Fact]
        public void ExcelRange_ImageExportAddsHyperlinkVisualHintWhenCellStyleDoesNot() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Links");
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(20));
            sheet.SetHyperlink(1, 1, "https://example.org/spec", display: "Spec", style: false);

            string hintedSvg = System.Text.Encoding.UTF8.GetString(sheet.Range("A1:A1").ToImage(new ExcelImageExportOptions { Format = OfficeIMO.Drawing.OfficeImageExportFormat.Svg, Gridlines = null }).Bytes);
            string plainSvg = System.Text.Encoding.UTF8.GetString(sheet.Range("A1:A1").ToImage(new ExcelImageExportOptions {
                Format = OfficeIMO.Drawing.OfficeImageExportFormat.Svg,
                Gridlines = null,
                Content = ExcelImageExportContent.Images | ExcelImageExportContent.Charts | ExcelImageExportContent.DrawingObjects | ExcelImageExportContent.ConditionalFormatting
            }).Bytes);
            ExcelRangeVisualInfo snapshot = sheet.Range("A1:A1").CreateVisualSnapshot();

            Assert.NotNull(snapshot.Cells[0].Hyperlink);
            Assert.True(snapshot.Cells[0].Hyperlink!.IsExternal);
            Assert.Equal("https://example.org/spec", snapshot.Cells[0].Hyperlink!.Target);
            Assert.Contains("#0563C1", hintedSvg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("text-decoration=\"underline\"", hintedSvg, StringComparison.Ordinal);
            Assert.DoesNotContain("#0563C1", plainSvg, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("text-decoration=\"underline\"", plainSvg, StringComparison.Ordinal);
        }

        [Fact]
        public void ExcelInspectionSnapshotExpandsWorksheetHyperlinkRangesToCells() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Links");
                sheet.Cell(1, 1).Value("First");
                sheet.Cell(1, 2).Value("Second");
                sheet.SetHyperlink(1, 1, "https://example.org/range", display: "First", style: false);
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(filePath, true)) {
                WorksheetPart worksheetPart = package.WorkbookPart!.WorksheetParts.Single();
                Hyperlink hyperlink = worksheetPart.Worksheet!.Descendants<Hyperlink>().Single();
                hyperlink.Reference = "A1:B1";
                worksheetPart.Worksheet.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly })) {
                ExcelWorkbookInfo snapshot = document.Inspect();
                ExcelWorksheetInfo worksheet = snapshot.Worksheets.Single();
                ExcelCellInfo first = worksheet.Cells.Single(cell => cell.Row == 1 && cell.Column == 1);
                ExcelCellInfo second = worksheet.Cells.Single(cell => cell.Row == 1 && cell.Column == 2);

                Assert.NotNull(first.Hyperlink);
                Assert.NotNull(second.Hyperlink);
                Assert.Equal("https://example.org/range", first.Hyperlink!.Target);
                Assert.Equal("https://example.org/range", second.Hyperlink!.Target);
            }
        }
    }
}
