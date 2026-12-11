using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class ExcelImageExportVisualBaselineTests {
        private const string TextSpillBaselineName = "officeimo-excel-image-text-spill";

        [Fact]
        public void TextSpillImageExportMatchesApprovedBaselines() {
            using ExcelBaselineFixture fixture = CreateTextSpillBaselineWorkbook();
            ExcelRange range = fixture.Sheet.Range("A1:E5");
            ExcelImageExportOptions options = CreateBaselineOptions();

            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            OfficeImageExportResult svg = range.ToImage(options.WithFormat(OfficeImageExportFormat.Svg));
            string svgText = System.Text.Encoding.UTF8.GetString(svg.Bytes);

            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeImageExportDiagnosticSeverity.Error);
            Assert.DoesNotContain(svg.Diagnostics, item => item.Severity == OfficeImageExportDiagnosticSeverity.Error);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.CellTextClipped && item.Source == "Spill!A2");
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.CellTextClipped && item.Source == "Spill!A3");
            Assert.Contains("Plain text spills through blanks", svgText, StringComparison.Ordinal);
            Assert.Contains("Rich", svgText, StringComparison.Ordinal);
            Assert.Contains("spill keeps runs", svgText, StringComparison.Ordinal);
            Assert.Contains("Stop", svgText, StringComparison.Ordinal);
            Assert.Contains("font-weight=\"700\"", svgText, StringComparison.Ordinal);
            Assert.Contains("font-style=\"italic\"", svgText, StringComparison.Ordinal);
            AssertRasterBaseline(TextSpillBaselineName + ".png", png.Bytes);
            AssertTextBaseline(TextSpillBaselineName + ".svg", svgText);
        }

        [Fact]
        public void ApprovedTextSpillBaselinesAreRenderableAndNonBlank() {
            string pngPath = Path.Combine(BaselineDirectory, TextSpillBaselineName + ".png");
            string svgPath = Path.Combine(BaselineDirectory, TextSpillBaselineName + ".svg");
            if (UpdateBaselines) {
                using ExcelBaselineFixture fixture = CreateTextSpillBaselineWorkbook();
                ExcelRange range = fixture.Sheet.Range("A1:E5");
                ExcelImageExportOptions options = CreateBaselineOptions();
                AssertRasterBaseline(TextSpillBaselineName + ".png", range.ToImage(options.WithFormat(OfficeImageExportFormat.Png)).Bytes);
                AssertTextBaseline(TextSpillBaselineName + ".svg", System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes));
            }

            Assert.True(File.Exists(pngPath), "Missing approved text-spill PNG baseline: " + pngPath);
            Assert.True(File.Exists(svgPath), "Missing approved text-spill SVG baseline: " + svgPath);

            OfficeRasterImage image = VisualBaselineTestSupport.DecodePng(File.ReadAllBytes(pngPath), "Approved text-spill PNG baseline is not a supported PNG file.");
            Assert.True(image.Width >= 600, "Text-spill PNG baseline width is unexpectedly small.");
            Assert.True(image.Height >= 180, "Text-spill PNG baseline height is unexpectedly small.");
            int nonBackgroundPixels = VisualBaselineTestSupport.CountNonBackgroundPixels(image, OfficeColor.White);
            Assert.True(nonBackgroundPixels >= 1400, "Text-spill PNG baseline appears blank or nearly blank. Visible pixels: " + nonBackgroundPixels + ".");

            string svg = File.ReadAllText(svgPath);
            Assert.Contains("<svg", svg, StringComparison.Ordinal);
            Assert.Contains("Excel Text Spill", svg, StringComparison.Ordinal);
            Assert.Contains("Plain text spills through blanks", svg, StringComparison.Ordinal);
            Assert.Contains("Rich", svg, StringComparison.Ordinal);
            Assert.Contains("Stop", svg, StringComparison.Ordinal);
            Assert.Contains("<clipPath", svg, StringComparison.Ordinal);
        }

        private static ExcelBaselineFixture CreateTextSpillBaselineWorkbook() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Spill");

            sheet.Cell(1, 1).Value("Excel Text Spill");
            sheet.Range("A1:E1").FillColor(global::OfficeIMO.OfficeColor.Parse("0F172A")).Color(global::OfficeIMO.OfficeColor.Parse("FFFFFF")).Bold();
            sheet.Cell(2, 1).Value("Plain text spills through blanks");
            sheet.Cell(2, 4).Value("Stop");
            sheet.Cell(2, 5).Value("occupied cell blocks");
            sheet.Cell(3, 1).RichText(
                new ExcelRichTextRun("Rich") { Bold = true, Color = global::OfficeIMO.OfficeColor.Parse("0F766E"), FontSize = global::OfficeIMO.OfficeLength.Points(12D) },
                new ExcelRichTextRun(" spill keeps runs") { Italic = true, Color = global::OfficeIMO.OfficeColor.Parse("7C3AED"), FontSize = global::OfficeIMO.OfficeLength.Points(12D) });
            sheet.Cell(3, 4).Value("Stop");
            sheet.Cell(3, 5).Value("rich text path");
            sheet.Cell(4, 1).Value("Wrapped\ncell text");
            sheet.Cell(4, 4).Value("No spill");
            sheet.Cell(5, 1).Value("Centered");
            sheet.Cell(5, 1).HorizontalAlignment(ExcelHorizontalAlignment.Center);
            sheet.Cell(5, 4).Value("Policy");

            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(9));
            sheet.ColumnWidth(2, ExcelColumnWidth.Characters(16));
            sheet.ColumnWidth(3, ExcelColumnWidth.Characters(16));
            sheet.ColumnWidth(4, ExcelColumnWidth.Characters(10));
            sheet.ColumnWidth(5, ExcelColumnWidth.Characters(18));
            sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(30)));
            sheet.RowHeight(2, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(28)));
            sheet.RowHeight(3, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(28)));
            sheet.RowHeight(4, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(42)));
            sheet.RowHeight(5, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(28)));

            for (int row = 2; row <= 5; row++) {
                sheet.Cell(row, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("F8FAFC"));
                sheet.Cell(row, 4).FillColor(global::OfficeIMO.OfficeColor.Parse("E2E8F0")).Bold();
                sheet.Cell(row, 5).Color(global::OfficeIMO.OfficeColor.Parse("475569"));
            }

            for (int row = 1; row <= 5; row++) {
                for (int column = 1; column <= 5; column++) {
                    sheet.Cell(row, column).Border(ExcelBorderStyle.Thin, global::OfficeIMO.OfficeColor.Parse("CBD5E1"));
                }
            }

            return new ExcelBaselineFixture(document, sheet);
        }
    }
}
