using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public sealed class ExcelRasterFormatExportTests {
        [Theory]
        [InlineData(OfficeImageExportFormat.Jpeg, OfficeImageFormat.Jpeg)]
        [InlineData(OfficeImageExportFormat.Tiff, OfficeImageFormat.Tiff)]
        [InlineData(OfficeImageExportFormat.Webp, OfficeImageFormat.Webp)]
        public void ExcelRange_ExportsSharedRasterFormats(
            OfficeImageExportFormat format,
            OfficeImageFormat expected) {
            string path = Path.Combine(Path.GetTempPath(), System.Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(path);
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Shared raster export");

            OfficeImageExportResult result = sheet.Range("A1:B2").ToImage(new ExcelImageExportOptions { Format = format });

            OfficeImageInfo info = OfficeImageReader.Identify(result.Bytes);
            Assert.Equal(format, result.Format);
            Assert.Equal(expected, info.Format);
            Assert.Equal(result.Width, info.Width);
            Assert.Equal(result.Height, info.Height);
        }

        [Theory]
        [InlineData(OfficeImageExportFormat.Jpeg, OfficeImageFormat.Jpeg)]
        [InlineData(OfficeImageExportFormat.Tiff, OfficeImageFormat.Tiff)]
        [InlineData(OfficeImageExportFormat.Webp, OfficeImageFormat.Webp)]
        public void ExcelWorksheet_ComposesInPngThenEncodesRequestedRasterFormat(
            OfficeImageExportFormat format,
            OfficeImageFormat expected) {
            string path = Path.Combine(Path.GetTempPath(), System.Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(path);
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Composed raster export");

            OfficeImageExportResult result = Assert.Single(sheet.ToImages(new ExcelImageExportOptions {
                Format = format,
                PageBreaks = ExcelImageExportPageBreaks.Manual
            }));

            Assert.Equal(expected, OfficeImageReader.Identify(result.Bytes).Format);
            Assert.Equal(format, result.Format);
        }

        [Fact]
        public void ExcelWorksheet_CompositionUsesRequestedFormatDensityInsteadOfWorkingPngDensity() {
            string path = Path.Combine(Path.GetTempPath(), System.Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(path);
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Format-specific density");
            sheet.PageSetup.Scale = 100; sheet.PageSetup.PaperSize = ExcelPaperSize.Letter;

            OfficeImageExportResult result = Assert.Single(sheet.ToImages(
                new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Jpeg,
                    PageBreaks = ExcelImageExportPageBreaks.Manual,
                    RasterEncoding = new OfficeRasterEncodingOptions {
                        Png = new OfficePngEncodeOptions {
                            DpiX = 96D,
                            DpiY = 96D
                        },
                        Jpeg = new OfficeJpegEncodeOptions {
                            DpiX = 300D,
                            DpiY = 240D
                        }
                    }
                }));

            Assert.Equal(300D, result.DpiX);
            Assert.Equal(240D, result.DpiY);
        }

        [Fact]
        public void ExcelWorksheet_PageCompositionPlansSafetyReductionBeforeAllocatingFinalCanvas() {
            string path = Path.Combine(Path.GetTempPath(), System.Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(path);
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Safety-limited page");
            sheet.PageSetup.Scale = 100; sheet.PageSetup.PaperSize = ExcelPaperSize.Letter;

            OfficeImageExportResult result = Assert.Single(sheet.ToImages(
                new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Png,
                    PageBreaks = ExcelImageExportPageBreaks.Manual,
                    Scale = 2D,
                    MaxRasterPixels = 100_000L
                }));

            Assert.True((long)result.Width * result.Height <= 100_000L);
            Assert.Contains(
                result.Diagnostics,
                diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.RasterScaleReduced &&
                    diagnostic.Location == "Data!pageSetup" && diagnostic.Message.Contains("paper size") && !diagnostic.Message.Contains("Range"));
            Assert.InRange((double)result.Width / result.Height, 8.4D / 11D, 8.6D / 11D);
        }

        [Fact]
        public void ExcelWorkbook_BatchSaveUsesTiffExtension() {
            string path = Path.Combine(Path.GetTempPath(), System.Guid.NewGuid() + ".xlsx");
            string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-" + System.Guid.NewGuid().ToString("N"));
            using ExcelDocument document = ExcelDocument.Create(path);
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Batch raster export");
            try {
                document.SaveAsImages(folder, new ExcelImageExportOptions { Format = OfficeImageExportFormat.Tiff });

                Assert.True(File.Exists(Path.Combine(folder, "Data.tiff")));
            } finally {
                if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
            }
        }
    }
}
