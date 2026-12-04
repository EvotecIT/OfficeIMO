using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void LegacyXls_NativeSave_WritesGray125PatternFillWhenColorsAreSpecified() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("PatternFills");
                    sheet.Cell(1, 1).SetValue("Gray125");
                    sheet.Cell(1, 1).SetFillColor(global::OfficeIMO.OfficeColor.Parse("#EEEEEE"));

                    uint baseStyleIndex = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single().StyleIndex ?? 0U;
                    uint gray125StyleIndex = 0U;
                    using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
                        Stylesheet stylesheet = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                        CellFormat baseFormat = stylesheet.CellFormats!.Elements<CellFormat>().ElementAt((int)baseStyleIndex);
                        var gray125Fill = new Fill(new PatternFill {
                            PatternType = PatternValues.Gray125,
                            ForegroundColor = new ForegroundColor { Rgb = "FF123456" },
                            BackgroundColor = new BackgroundColor { Rgb = "FFABCDEF" }
                        });

                        stylesheet.Fills!.Append(gray125Fill);
                        stylesheet.Fills.Count = (uint)stylesheet.Fills.Count();
                        var gray125Format = (CellFormat)baseFormat.CloneNode(true);
                        gray125Format.FillId = stylesheet.Fills.Count!.Value - 1;
                        gray125Format.ApplyFill = true;
                        stylesheet.CellFormats.Append(gray125Format);
                        stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();
                        gray125StyleIndex = stylesheet.CellFormats.Count!.Value - 1;
                    });
                    ExcelGridCell cell = ExcelWorksheetScan.Cells(edited.Sheets[0].GetOrCreateSheetData()).Single();
                    cell.StyleIndex = gray125StyleIndex;

                    edited.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorkbook workbook = result.Workbook;
                LegacyXlsWorksheet worksheet = Assert.Single(workbook.Worksheets);
                LegacyXlsCell filledCell = Assert.Single(worksheet.Cells, cell => cell.Row == 1 && cell.Column == 1);
                LegacyXlsCellFormat cellFormat = workbook.CellFormats[filledCell.StyleIndex];
                Assert.True(cellFormat.ApplyFill);
                Assert.Equal((byte)17, cellFormat.FillPattern);
                Assert.True(workbook.TryResolveColor(cellFormat.FillForegroundColorIndex, out string? foregroundColor));
                Assert.Equal("FF123456", foregroundColor);
                Assert.True(workbook.TryResolveColor(cellFormat.FillBackgroundColorIndex, out string? backgroundColor));
                Assert.Equal("FFABCDEF", backgroundColor);

                ExcelGridCell projectedCell = ExcelWorksheetScan.Cells(result.Document.Sheets[0].GetOrCreateSheetData()).Single();
                Stylesheet projectedStylesheet = result.Document.SdkWorkbookPart().WorkbookStylesPart!.Stylesheet!;
                CellFormat projectedFormat = projectedStylesheet.CellFormats!.Elements<CellFormat>().ElementAt((int)projectedCell.StyleIndex!.Value);
                Fill projectedFill = projectedStylesheet.Fills!.Elements<Fill>().ElementAt((int)projectedFormat.FillId!.Value);
                Assert.Equal(PatternValues.Gray125, projectedFill.PatternFill!.PatternType!.Value);
                Assert.Equal("FF123456", projectedFill.PatternFill.ForegroundColor!.Rgb!.Value);
                Assert.Equal("FFABCDEF", projectedFill.PatternFill.BackgroundColor!.Rgb!.Value);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }
    }
}
