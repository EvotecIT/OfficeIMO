using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public class ExcelImageExportHiddenLayoutTests {
        [Fact]
        public void ExcelRange_ImageExportOmitsHiddenRowsColumnsAndReportsHiddenAnchoredObjects() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Hidden");
            sheet.Cell(1, 1).Value("Visible A");
            sheet.Cell(1, 2).Value("Hidden B");
            sheet.Cell(1, 3).Value("Visible C");
            sheet.Cell(2, 1).Value("Hidden Row");
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(2, 3).Value(20);
            sheet.Cell(3, 1).Value("Visible Row");
            sheet.Cell(3, 2).Value(30);
            sheet.Cell(3, 3).Value(40);
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(12));
            sheet.ColumnWidth(2, ExcelColumnWidth.Characters(12));
            sheet.ColumnWidth(3, ExcelColumnWidth.Characters(12));
            sheet.RowHeight(1, OfficeIMO.OfficeLength.Points(24));
            sheet.RowHeight(2, OfficeIMO.OfficeLength.Points(24));
            sheet.RowHeight(3, OfficeIMO.OfficeLength.Points(24));
            sheet.ColumnHidden(2, true);
            sheet.RowHidden(2, true);
            sheet.AddImage(1, 2, CreateSolidPng(12, 10, OfficeColor.FromRgb(220, 38, 38)), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(12),
                Height = OfficeIMO.OfficeLength.Pixels(10),
                Name = "HiddenLogo"
            });
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:C3", new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 3, Width = OfficeLength.Pixels(160), Height = OfficeLength.Pixels(90), Title = "Hidden Chart" });

            ExcelRange range = sheet.Range("A1:C3");
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot();
            OfficeImageExportResult png = range.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });
            ExcelRangeVisualInfo includeHidden = range.CreateVisualSnapshot(new ExcelImageExportOptions { HiddenContent = ExcelHiddenContent.RowsAndColumns });
            OfficeImageExportResult includeHiddenPng = range.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null , HiddenContent = ExcelHiddenContent.RowsAndColumns });

            Assert.Equal(new[] { 1, 3 }, snapshot.Columns.Select(column => column.Index).ToArray());
            Assert.Equal(new[] { 1, 3 }, snapshot.Rows.Select(row => row.Index).ToArray());
            Assert.DoesNotContain(snapshot.Cells, cell => cell.Text == "Hidden B" || cell.Text == "Hidden Row");
            Assert.Empty(snapshot.Images);
            Assert.Empty(snapshot.Charts);
            AssertDiagnostic(snapshot.Diagnostics, ExcelImageExportDiagnosticCodes.HiddenRowsOmitted, "Hidden!A1:C3");
            AssertDiagnostic(snapshot.Diagnostics, ExcelImageExportDiagnosticCodes.HiddenColumnsOmitted, "Hidden!A1:C3");
            AssertDiagnostic(snapshot.Diagnostics, ExcelImageExportDiagnosticCodes.ImageAnchorHidden, "Hidden!HiddenLogo");
            AssertDiagnosticSourcePrefix(snapshot.Diagnostics, ExcelImageExportDiagnosticCodes.ChartAnchorHidden, "Hidden!Chart");
            AssertDiagnostic(png.Diagnostics, ExcelImageExportDiagnosticCodes.HiddenRowsOmitted, "Hidden!A1:C3");
            AssertDiagnostic(png.Diagnostics, ExcelImageExportDiagnosticCodes.HiddenColumnsOmitted, "Hidden!A1:C3");
            AssertDiagnostic(png.Diagnostics, ExcelImageExportDiagnosticCodes.ImageAnchorHidden, "Hidden!HiddenLogo");
            AssertDiagnosticSourcePrefix(png.Diagnostics, ExcelImageExportDiagnosticCodes.ChartAnchorHidden, "Hidden!Chart");

            Assert.Equal(new[] { 1, 2, 3 }, includeHidden.Columns.Select(column => column.Index).ToArray());
            Assert.Equal(new[] { 1, 2, 3 }, includeHidden.Rows.Select(row => row.Index).ToArray());
            Assert.Contains(includeHidden.Cells, cell => cell.Text == "Hidden B");
            Assert.Contains(includeHidden.Cells, cell => cell.Text == "Hidden Row");
            Assert.Single(includeHidden.Images);
            Assert.Single(includeHidden.Charts);
            Assert.DoesNotContain(includeHidden.Diagnostics, diagnostic => diagnostic.Code.StartsWith("excel-hidden-", StringComparison.Ordinal));
            Assert.DoesNotContain(includeHidden.Diagnostics, diagnostic => diagnostic.Code.EndsWith("AnchorHidden", StringComparison.Ordinal));

            // The chart starts in the hidden row above this range and reaches into it; the picture does not.
            ExcelRangeVisualInfo below = sheet.Range("A3:C6").CreateVisualSnapshot();
            Assert.Empty(below.Charts);
            AssertDiagnosticSourcePrefix(below.Diagnostics, ExcelImageExportDiagnosticCodes.ChartAnchorHidden, "Hidden!Chart");
            Assert.DoesNotContain(below.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ImageAnchorHidden);

            OfficeImageInfo defaultInfo = OfficeImageReader.Identify(png.Bytes);
            OfficeImageInfo includeHiddenInfo = OfficeImageReader.Identify(includeHiddenPng.Bytes);
            Assert.True(includeHiddenInfo.Width > defaultInfo.Width, $"Expected including hidden columns to make the PNG wider. default={defaultInfo.Width}, includeHidden={includeHiddenInfo.Width}");
            Assert.True(includeHiddenInfo.Height > defaultInfo.Height, $"Expected including hidden rows to make the PNG taller. default={defaultInfo.Height}, includeHidden={includeHiddenInfo.Height}");
        }

        [Fact]
        public void ExcelRange_ImageExportOmitsDefaultHiddenRowsUnlessExplicitlyVisible() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("DefaultHidden");
            sheet.Cell(1, 1).Value("Hidden by default");
            sheet.Cell(2, 1).Value("Visible override");
            sheet.Cell(3, 1).Value("Hidden by default too");
            sheet.DefaultRowHeight(OfficeIMO.OfficeLength.Points(18D),hidden: true);
            sheet.RowHeight(2, OfficeIMO.OfficeLength.Points(18D));

            ExcelRange range = sheet.Range("A1:A3");
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null });
            ExcelRangeVisualInfo includeHidden = range.CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null , HiddenContent = ExcelHiddenContent.RowsAndColumns });

            ExcelVisualRow row = Assert.Single(snapshot.Rows);
            Assert.Equal(2, row.Index);
            ExcelVisualCell cell = Assert.Single(snapshot.Cells);
            Assert.Equal("Visible override", cell.Text);
            AssertDiagnostic(snapshot.Diagnostics, ExcelImageExportDiagnosticCodes.HiddenRowsOmitted, "DefaultHidden!A1:A3");
            Assert.Equal(new[] { 1, 2, 3 }, includeHidden.Rows.Select(item => item.Index).ToArray());
        }

        [Fact]
        public void ExcelWorksheet_DefaultImageExportSkipsHiddenImageAnchorsWhenExpandingUsedRange() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("HiddenAnchor");
            sheet.Cell(1, 1).Value("Visible");
            sheet.ColumnHidden(10, true);
            sheet.AddImage(1, 10, CreateSolidPng(24, 18, OfficeColor.FromRgb(220, 38, 38)), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(24),
                Height = OfficeIMO.OfficeLength.Pixels(18),
                Name = "HiddenLogo"
            });

            OfficeImageExportResult defaultResult = sheet.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });
            OfficeImageExportResult includeHiddenResult = sheet.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null , HiddenContent = ExcelHiddenContent.RowsAndColumns });

            Assert.Equal("HiddenAnchor!A1:A1", defaultResult.Source);
            Assert.Equal("HiddenAnchor!A1:J1", includeHiddenResult.Source);
            Assert.True(includeHiddenResult.Width > defaultResult.Width, $"Expected including the hidden anchored image to expand the default range. default={defaultResult.Width}, includeHidden={includeHiddenResult.Width}");
        }

        [Fact]
        public void ExcelWorksheet_DefaultImageExportSkipsDefaultHiddenImageAnchorsWhenExpandingUsedRange() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("DefaultHiddenAnchor");
            sheet.Cell(1, 1).Value("Visible");
            sheet.DefaultRowHeight(OfficeIMO.OfficeLength.Points(18D),hidden: true);
            sheet.RowHeight(1, OfficeIMO.OfficeLength.Points(18D));
            sheet.AddImage(10, 1, CreateSolidPng(24, 18, OfficeColor.FromRgb(220, 38, 38)), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(24),
                Height = OfficeIMO.OfficeLength.Pixels(18),
                Name = "DefaultHiddenLogo"
            });

            OfficeImageExportResult defaultResult = sheet.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });
            OfficeImageExportResult includeHiddenResult = sheet.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null , HiddenContent = ExcelHiddenContent.RowsAndColumns });

            Assert.Equal("DefaultHiddenAnchor!A1:A1", defaultResult.Source);
            Assert.Equal("DefaultHiddenAnchor!A1:A10", includeHiddenResult.Source);
            Assert.True(includeHiddenResult.Height > defaultResult.Height, $"Expected including the default-hidden anchored image to expand the default range. default={defaultResult.Height}, includeHidden={includeHiddenResult.Height}");
        }

        [Fact]
        public void ExcelWorkbook_DefaultImageExportSkipsHiddenSheetsUnlessRequested() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet visible = document.AddSheet("Visible");
            ExcelSheet hidden = document.AddSheet("Hidden");
            ExcelSheet veryHidden = document.AddSheet("VeryHidden");
            visible.Cell(1, 1).Value("Visible");
            hidden.Cell(1, 1).Value("Hidden");
            veryHidden.Cell(1, 1).Value("Very hidden");
            hidden.Hidden(true);
            veryHidden.VeryHidden(true);

            IReadOnlyList<OfficeImageExportResult> defaultResults = document.ToImages(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
            IReadOnlyList<OfficeImageExportResult> explicitResults = document.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                PageSelector = OfficePageSelector.Parse("Hidden")
            });
            IReadOnlyList<OfficeImageExportResult> includeHiddenResults = document.ToImages(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg, HiddenContent = ExcelHiddenContent.Sheets
            });

            Assert.Equal(new[] { "Visible" }, defaultResults.Select(result => result.Name).ToArray());
            OfficeImageExportResult explicitResult = Assert.Single(explicitResults);
            Assert.Equal("Hidden", explicitResult.Name);
            Assert.Equal(new[] { "Visible", "Hidden", "VeryHidden" }, includeHiddenResults.Select(result => result.Name).ToArray());
        }

        [Fact]
        public void ExcelWorksheet_DefaultImageExportUsesVisibleExtentsAcrossHiddenColumns() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("VisibleExtent");
            sheet.Cell(1, 1).Value("Visible");
            sheet.ColumnHidden(2, true);
            sheet.AddImage(1, 1, CreateSolidPng(120, 18, OfficeColor.FromRgb(37, 99, 235)), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(120),
                Height = OfficeIMO.OfficeLength.Pixels(18),
                Name = "VisibleLogo"
            });

            OfficeImageExportResult result = sheet.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });

            Assert.Equal("VisibleExtent!A1:C1", result.Source);
            Assert.True(result.Width > 100, $"Expected the visible canvas to extend beyond column A when hidden column B has no visible width. width={result.Width}");
        }

        [Fact]
        public void ExcelWorksheet_DefaultImageExportIncludesImageAnchorOffsetsWhenExpandingUsedRange() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("OffsetImage");
            sheet.Cell(1, 1).Value("Visible");
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(8));
            sheet.ColumnWidth(2, ExcelColumnWidth.Characters(8));
            sheet.AddImage(1, 1, CreateSolidPng(80, 18, OfficeColor.FromRgb(37, 99, 235)), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(80),
                Height = OfficeIMO.OfficeLength.Pixels(18),
                OffsetX = OfficeIMO.OfficeLength.Pixels(58),
                Name = "OffsetLogo"
            });

            OfficeImageExportResult result = sheet.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });

            Assert.Equal("OffsetImage!A1:C1", result.Source);
        }

        [Theory]
        [InlineData(32D, 12D)]
        [InlineData(64D, 20D)]
        [InlineData(128D, 40D)]
        public void ExcelWorksheet_TwoCellImageUsedRangeFollowsExportGridMarkers(double columnWidth, double rowHeight) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("GridImage");
            sheet.Cell(1, 1).Value("Only cell");
            sheet.AddImage("B2:C3", CreateSolidPng(2, 2, OfficeColor.SteelBlue), new ExcelImageOptions { ContentType = "image/png" });
            var options = new ExcelImageExportOptions {
                Gridlines = null, DefaultColumnWidth = OfficeLength.Pixels(columnWidth), DefaultRowHeight = OfficeLength.Pixels(rowHeight)
            };

            OfficeImageExportResult png = sheet.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            ExcelRangeVisualInfo snapshot = sheet.CreateVisualSnapshot(options);

            Assert.Equal("GridImage!A1:C3", png.Source);
            Assert.Equal("A1:C3", snapshot.Range);
            Assert.Single(snapshot.Images);
        }

        [Fact]
        public void ExcelWorksheet_DefaultPngExportExpandsRangeForMalformedImageAnchors() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("unsupported-image");
            sheet.Cell(1, 1).Value("Visible");
            sheet.AddImage(12, 8, CreateMinimalJpegHeader(), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/jpeg",
                Width = OfficeIMO.OfficeLength.Pixels(64),
                Height = OfficeIMO.OfficeLength.Pixels(32),
                Name = "JpegOutside"
            });

            OfficeImageExportResult png = sheet.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });
            ExcelRangeVisualInfo snapshot = sheet.CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null });

            Assert.Equal("unsupported-image!A1:H13", png.Source);
            Assert.Equal("A1:H13", snapshot.Range);
            Assert.Contains(
                png.Diagnostics,
                diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeOmitted
                    && diagnostic.Location == "unsupported-image!JpegOutside");
            Assert.Contains(snapshot.Images, image => image.Name == "JpegOutside" && image.DetectedFormat == OfficeImageFormat.Jpeg);
        }

        [Fact]
        public void ExcelRange_ImageExportEvaluatesConditionalFormattingForMergeOriginOutsideSelectedRange() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("MergeCf");
            sheet.Cell(1, 1).Value(20);
            sheet.Range("A1:B1").Merge();
            sheet.Range("A1:B1").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "10", fillColor: global::OfficeIMO.OfficeColor.Parse("C6EFCE"));

            ExcelRangeVisualInfo snapshot = sheet.Range("B1:C1").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null });

            ExcelVisualCell origin = Assert.Single(snapshot.Cells, cell => cell.Row == 1 && cell.Column == 1);
            Assert.Equal("FFC6EFCE", origin.Style.FillColorArgb);
        }

        private static void AssertDiagnostic(IReadOnlyList<OfficeDiagnostic> diagnostics, string code, string source) {
            OfficeDiagnostic diagnostic = Assert.Single(diagnostics, item => item.Code == code);
            Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.Equal(source, diagnostic.Location);
        }

        private static void AssertDiagnosticSourcePrefix(IReadOnlyList<OfficeDiagnostic> diagnostics, string code, string sourcePrefix) {
            OfficeDiagnostic diagnostic = Assert.Single(diagnostics, item => item.Code == code);
            Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.StartsWith(sourcePrefix, diagnostic.Location, StringComparison.Ordinal);
        }

        private static byte[] CreateSolidPng(int width, int height, OfficeColor color) {
            OfficeRasterImage image = new OfficeRasterImage(width, height, OfficeColor.Transparent);
            image.Fill(color);
            return OfficePngWriter.Encode(image);
        }

        private static byte[] CreateMinimalJpegHeader() {
            return new byte[] {
                0xFF, 0xD8,
                0xFF, 0xE0, 0x00, 0x10,
                0x4A, 0x46, 0x49, 0x46, 0x00,
                0x01, 0x01, 0x00,
                0x00, 0x01, 0x00, 0x01,
                0x00, 0x00,
                0xFF, 0xC0, 0x00, 0x11,
                0x08,
                0x00, 0x01,
                0x00, 0x01,
                0x03,
                0x01, 0x11, 0x00,
                0x02, 0x11, 0x00,
                0x03, 0x11, 0x00,
                0xFF, 0xD9
            };
        }
    }
}
