using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class ExcelImageExportTests {
        [Theory]
        [InlineData(OfficeImageExportFormat.Png)]
        [InlineData(OfficeImageExportFormat.Svg)]
        [InlineData(OfficeImageExportFormat.Jpeg)]
        [InlineData(OfficeImageExportFormat.Tiff)]
        [InlineData(OfficeImageExportFormat.Webp)]
        public void ExcelChart_ExportsDirectlyThroughSharedImageContract(OfficeImageExportFormat format) {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Summary");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Open");
            sheet.Cell(2, 2).Value(12);
            sheet.Cell(3, 1).Value("Closed");
            sheet.Cell(3, 2).Value(30);
            ExcelChart chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Ticket status" });
            chart.Name = "TicketStatus";

            OfficeImageExportResult result = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = format });

            Assert.Equal(format, result.Format);
            Assert.Equal("TicketStatus", result.Name);
            Assert.Equal("Summary!TicketStatus", result.Source);
            Assert.True(result.Width > 0);
            Assert.True(result.Height > 0);
            Assert.True(result.Length > 0);
        }

        // Excel gives an 18-point title of a 360-point chart a twentieth of its width, whatever the scale of the picture.
        [Theory]
        [InlineData(1D)]
        [InlineData(1.1D)]
        [InlineData(2D)]
        public void ChartsInSheetImagesAndAloneAreLaidOutInPoints(double scale) {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Summary");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Open");
            sheet.Cell(2, 2).Value(12);
            ExcelChart chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Points(360), Height = OfficeLength.Points(216), Title = "Ticket status" });
            string width = (480 * scale).ToString("0.###", CultureInfo.InvariantCulture), height = (288 * scale).ToString("0.###", CultureInfo.InvariantCulture);
            var range = new ExcelImageExportOptions { Scale = scale, Format = OfficeImageExportFormat.Svg };
            var alone = new OfficeIMO.OfficeChartImageExportOptions { Scale = scale, Format = OfficeImageExportFormat.Svg };

            // A requested size is the size of the picture, also when its points are no whole number.
            OfficeImageExportResult sized = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Scale = scale, Width = 480, Height = 288, Format = OfficeImageExportFormat.Png });
            Assert.Equal((480, 288), (sized.Width, sized.Height));

            Assert.Contains($"width=\"{width}\" height=\"{height}\" viewBox=\"0 0 360 216\"", Encoding.UTF8.GetString(sheet.ToImage(range).Bytes), StringComparison.Ordinal);
            Assert.Contains($"width=\"{Math.Ceiling(Math.Round(480 * scale, 6))}px\" height=\"{Math.Ceiling(Math.Round(288 * scale, 6))}px\" viewBox=\"0 0 360 216\"", Encoding.UTF8.GetString(chart.ToImage(alone).Bytes), StringComparison.Ordinal);

            // The raster picture of the sheet shows the same chart, pixel by pixel where the chart starts on a whole pixel.
            if (scale % 1D != 0D) return;
            ExcelVisualChart placed = Assert.Single(sheet.Range("A1:N20").CreateVisualSnapshot(range).Charts);
            Assert.True(OfficePngReader.TryDecode(sheet.Range("A1:N20").ToImage(range.WithFormat(OfficeImageExportFormat.Png)).Bytes, out OfficeRasterImage? sheetImage));
            alone.Format = OfficeImageExportFormat.Png;
            Assert.True(OfficePngReader.TryDecode(chart.ToImage(alone).Bytes, out OfficeRasterImage? chartImage));
            Assert.Equal(((int)(480 * scale), (int)(288 * scale)), (chartImage!.Width, chartImage.Height));
            int left = (int)(placed.X * scale), top = (int)(placed.Y * scale);
            Assert.All(Enumerable.Range(0, chartImage.Height), y => Assert.All(Enumerable.Range(0, chartImage.Width),
                x => Assert.Equal(chartImage.GetPixel(x, y), sheetImage!.GetPixel(left + x, top + y))));
        }

        [Fact]
        public void ExcelChart_UsesTheSharedFluentImageBuilder() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Summary");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Open");
            sheet.Cell(2, 2).Value(12);
            ExcelChart chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Ticket status" });

            byte[] result = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Webp, Scale = 1.25D }).Bytes;

            Assert.Equal(OfficeImageFormat.Webp, OfficeImageReader.Identify(result).Format);
            Assert.NotEmpty(result);
        }

        [Theory]
        [InlineData(OfficeImageExportFormat.Png)]
        [InlineData(OfficeImageExportFormat.Svg)]
        public void ExcelChart_FitWithinAppliesToRasterAndSvg(OfficeImageExportFormat format) {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Summary");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Open");
            sheet.Cell(2, 2).Value(12);
            ExcelChart chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Bounded chart" });

            byte[] result = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions {
                Format = format, Scale = 2D, MaxOutputWidth = 180, MaxOutputHeight = 100
            }).Bytes;

            OfficeImageInfo info = OfficeImageReader.Identify(result);
            Assert.True(info.Width <= 180);
            Assert.True(info.Height <= 100);
        }

        [Theory]
        [InlineData(OfficeImageExportFormat.Png)]
        [InlineData(OfficeImageExportFormat.Svg)]
        public void ExcelChart_PreservesSmallAnchoredDimensions(OfficeImageExportFormat format) {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Summary");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Open");
            sheet.Cell(2, 2).Value(12);
            ExcelChart chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(160), Height = OfficeLength.Pixels(90), Title = "Small chart" });

            OfficeImageExportResult result = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = format });

            Assert.Equal(160, result.Width);
            Assert.Equal(90, result.Height);
        }

        [Fact]
        public void ExcelChart_SvgUsesRequestedExportBackgroundWhenChartHasNoFill() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Summary");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Open");
            sheet.Cell(2, 2).Value(12);
            ExcelChart chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), Title = "Transparent chart" });
            chart.ChartAreaStyle(noFill: true, noLine: true);

            string svg = Encoding.UTF8.GetString(chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg, BackgroundColor = OfficeColor.FromRgb(12, 34, 56) }).Bytes);

            Assert.Contains("#0C2238", svg, System.StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void ExcelChart_DirectExportUsesAbsoluteAnchorDimensions() {
            string filePath = Path.Combine(Path.GetTempPath(), System.Guid.NewGuid() + ".xlsx");
            try {
                using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                    ExcelSheet sheet = document.AddSheet("Summary");
                    sheet.Cell(1, 1).Value("Category");
                    sheet.Cell(1, 2).Value("Value");
                    sheet.Cell(2, 1).Value("Open");
                    sheet.Cell(2, 2).Value(12);
                    sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), Title = "Absolute chart" });
                    document.Save();
                }

                MoveFirstChartToAbsoluteAnchor(
                    filePath,
                    xPixels: 40,
                    yPixels: 30,
                    widthPixels: 210,
                    heightPixels: 110);

                using ExcelDocument loaded = ExcelDocument.Load(filePath);
                ExcelChart chart = Assert.Single(loaded.Sheets.Single().Charts);
                OfficeImageExportResult result = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png });

                Assert.Equal(210, result.Width);
                Assert.Equal(110, result.Height);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }
    }
}
