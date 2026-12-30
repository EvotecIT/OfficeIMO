using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests {
    public class ExcelImageExportPrintTitleTests {
        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportRepeatsPrintTitleColumns() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.PrintTitles(firstRow: null, lastRow: null, firstColumn: 1, lastColumn: 1);
            sheet.AddManualColumnPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            Assert.Equal(2, results.Count);
            Assert.Equal("Report!C1:D4", results[1].Source);
            Assert.DoesNotContain(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PrintTitlesUnsupported);
            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.Contains(">A1<", svg);
            Assert.Contains(">C1<", svg);
        }

        // Titles, body, charts and page headers are drawn apart, but the page needs each font once with the text of all of them.
        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportEmbedsEachFontOnce() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).Value("Quarter");
            for (int row = 2; row <= 6; row++) sheet.Cell(row, 1).Value("Body" + row);
            sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 1, firstColumn: null, lastColumn: null);
            sheet.PageSetup.Header.Center.Text = "Zenith";
            sheet.AddManualRowPageBreak(3, save: false);
            byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "OfficeIMOBaselineSans-Regular.ttf"));
            var options = new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg, Scope = ExcelImageExportScope.Range, Range = "A1:J6", PageBreaks = ExcelImageExportPageBreaks.Manual };
            foreach (string family in new[] { "Aptos", "Calibri", "Arial" }) options.Fonts.Add(family, font);

            IReadOnlyList<OfficeImageExportResult> pages = sheet.ToImages(options);

            Assert.Equal(2, pages.Count);
            string svg = Encoding.UTF8.GetString(pages[1].Bytes);
            Assert.Contains("Zenith", svg, StringComparison.Ordinal);
            Assert.Contains("Quarter", svg, StringComparison.Ordinal);
            string[] rules = System.Text.RegularExpressions.Regex.Matches(svg, "@font-face\\{font-family:\"([^\"]*)\"")
                .Cast<System.Text.RegularExpressions.Match>().Select(match => match.Groups[1].Value).ToArray();
            Assert.NotEmpty(rules);
            Assert.Equal(rules.Distinct(), rules);
            Assert.True(OfficeSvgDrawingReader.TryRead(pages[1].Bytes, null, out OfficeDrawing? page, out _));
            foreach (string text in new[] { "Zenith", "Quarter", "Body6" }) {
                Assert.Contains(page!.Fonts.Faces, face => face.Bytes.Length < font.Length && face.Covers(text));
            }
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedImageExportRepeatsPrintTitleCorner() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 1, firstColumn: 1, lastColumn: 1);
            sheet.AddManualRowPageBreak(2, save: false);
            sheet.AddManualColumnPageBreak(2, save: false);

            var options = new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            };
            IReadOnlyList<OfficeImageExportResult> svgResults = sheet.ToImages(options.WithFormat(OfficeImageExportFormat.Svg));
            IReadOnlyList<OfficeImageExportResult> pngResults = sheet.ToImages(options.WithFormat(OfficeImageExportFormat.Png));
            OfficeImageExportResult bodyOnly = sheet.ToImage(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "C3:D4",
                Gridlines = null
            });

            Assert.Equal("Report!C3:D4", svgResults[3].Source);
            Assert.DoesNotContain(svgResults[3].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PrintTitlesUnsupported);
            string svg = Encoding.UTF8.GetString(svgResults[3].Bytes);
            Assert.Contains(">A1<", svg);
            Assert.Contains(">C1<", svg);
            Assert.Contains(">A3<", svg);
            Assert.Contains(">C3<", svg);

            OfficeImageInfo composedInfo = OfficeImageReader.Identify(pngResults[3].Bytes);
            OfficeImageInfo bodyInfo = OfficeImageReader.Identify(bodyOnly.Bytes);
            Assert.True(composedInfo.Width > bodyInfo.Width);
            Assert.True(composedInfo.Height > bodyInfo.Height);
        }

        private static void FillPageBreakGrid(ExcelSheet sheet) {
            for (int row = 1; row <= 4; row++) {
                for (int column = 1; column <= 4; column++) {
                    sheet.Cell(row, column).Value(ExcelA1.CellReference(row, column));
                }
            }
        }
    }
}
