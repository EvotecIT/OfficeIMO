using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using System.Globalization;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests {
    public class ExcelImageExportHeaderFooterTests {
        [Fact]
        public void ExcelWorksheet_ComposedRasterExportHonorsEncodedByteLimitAndCancellation() {
            using var stream = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("Bounded");
            sheet.Cell(1, 1).Value("Composed Excel raster export");
            sheet.PageSetup.Header.Center.Text = "Header";
            sheet.PageSetup.Footer.Center.Text = "Footer";
            var options = new ExcelImageExportOptions {
                MaxOutputBytes = 8L
            };

            OfficeImageExportBatchLimitException exception = Assert.Throws<OfficeImageExportBatchLimitException>(() =>
                sheet.ToImage(options.WithFormat(OfficeImageExportFormat.Png)));
            OfficeImageExportBatchLimitException batchException = Assert.Throws<OfficeImageExportBatchLimitException>(() =>
                sheet.ToImages(
                    new ExcelImageExportOptions {
                        Format = OfficeImageExportFormat.Png,
                        MaxOutputBytes = 8L,
                        PageBreaks = ExcelImageExportPageBreaks.Manual
                    }));

            Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), exception.LimitName);
            Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), batchException.LimitName);
            Assert.Throws<OperationCanceledException>(() =>
                sheet.ToImage(cancellationToken: new System.Threading.CancellationToken(canceled: true)).Bytes);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgCompositionHonorsAggregateEncodedByteLimit() {
            using var stream = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("BoundedSvg");
            FillPageBreakGrid(sheet);
            sheet.Cell(3, 1).Value(new string('\u754c', 10_000));
            sheet.PageSetup.Header.Center.Text = "Bounded header";
            sheet.PageSetup.Footer.Center.Text = "Bounded footer";
            sheet.AddManualRowPageBreak(2, save: false);
            var options = new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.Range, Range = "A1:AZ4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null,
                MaxOutputBytes = 1_024L
            };

            OfficeImageExportBatchLimitException exception = Assert.Throws<OfficeImageExportBatchLimitException>(() =>
                sheet.ToImages(options.WithFormat(OfficeImageExportFormat.Svg)));

            Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), exception.LimitName);
            Assert.Equal(options.MaxOutputBytes, exception.Maximum);
            Assert.True(exception.Actual > exception.Maximum);
        }

        [Fact]
        public void ExcelWorksheet_DirectSvgCompositionHonorsEncodedByteLimit() {
            using var stream = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("BoundedDirectSvg");
            for (int row = 1; row <= 100; row++) {
                sheet.Cell(row, 1).Value("Bounded direct SVG row " + row.ToString(CultureInfo.InvariantCulture));
            }
            var options = new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.Range, Range = "A1:A100",
                Gridlines = null,
                MaxOutputBytes = 1_024L
            };

            OfficeImageExportBatchLimitException exception = Assert.Throws<OfficeImageExportBatchLimitException>(() =>
                sheet.ToImage(options.WithFormat(OfficeImageExportFormat.Svg)));

            Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), exception.LimitName);
            Assert.Equal(options.MaxOutputBytes, exception.Maximum);
            Assert.True(exception.Actual > exception.Maximum);
        }

        [Fact]
        public void ExcelWorksheet_FinalJpegLimitDoesNotRejectTheLargerIntermediatePng() {
            using var stream = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("FinalLimit");
            OfficeRasterImage source = CreateNoiseImage(320, 180);
            sheet.AddImage(1, 1, OfficePngWriter.Encode(source), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(320),
                Height = OfficeIMO.OfficeLength.Pixels(180),
                Name = "Noise"
            });

            OfficeImageExportResult png = sheet.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png });
            OfficeImageExportResult jpeg = sheet.ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Jpeg });
            Assert.True(png.Bytes.LongLength > jpeg.Bytes.LongLength);

            OfficeImageExportResult limited = sheet.ToImage(
                new ExcelImageExportOptions { Format = OfficeImageExportFormat.Jpeg, MaxOutputBytes = jpeg.Bytes.LongLength });

            Assert.Equal(jpeg.Bytes, limited.Bytes);
            Assert.True(limited.Bytes.LongLength <= jpeg.Bytes.LongLength);
        }

        [Fact]
        public void ExcelWorksheet_PageSetupIntermediateRespectsEncodedByteLimit() {
            using var stream = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("FinalPngLimit");
            OfficeRasterImage source = CreateNoiseImage(1200, 900);
            sheet.AddImage(1, 1, OfficePngWriter.Encode(source), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(1200),
                Height = OfficeIMO.OfficeLength.Pixels(900),
                Name = "Noise"
            });
            sheet.PageSetup.Scale = 10; sheet.PageSetup.PaperSize = ExcelPaperSize.Letter;

            var contentOptions = new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.Range, Range = "A1:T50",
                Gridlines = null
            };
            OfficeImageExportResult content = sheet.ToImage(contentOptions.WithFormat(OfficeImageExportFormat.Png));

            var pageOptions = new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.Range, Range = "A1:T50",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            };
            OfficeImageExportResult page = Assert.Single(sheet.ToImages(pageOptions.WithFormat(OfficeImageExportFormat.Png)));
            Assert.True(content.Bytes.LongLength > page.Bytes.LongLength);

            pageOptions.MaxOutputBytes = page.Bytes.LongLength;
            OfficeImageExportBatchLimitException failure = Assert.Throws<OfficeImageExportBatchLimitException>(() =>
                sheet.ToImages(pageOptions.WithFormat(OfficeImageExportFormat.Png)));

            Assert.Equal(nameof(OfficeImageExportOptions.MaxOutputBytes), failure.LimitName);
            Assert.Equal(pageOptions.MaxOutputBytes, failure.Maximum);
            Assert.True(failure.Actual > failure.Maximum);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportRendersPlainHeaderFooterText() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Text = "Confidential";
            sheet.PageSetup.Footer.Right.Text = "Draft";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:AZ4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            Assert.Equal(2, results.Count);
            Assert.All(results, result => Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported));
            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.Contains("font-family=\"Aptos, Arial, sans-serif\"", svg);
            Assert.Contains(">Confidential<", svg);
            Assert.Contains(">Draft<", svg);
            Assert.Contains(">A3<", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgFitIncludesFinalHeaderFooterBands() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Text = "Confidential";
            sheet.PageSetup.Footer.Right.Text = "Draft";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(
                new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Scope = ExcelImageExportScope.Range, Range = "A1:AZ4",
                    PageBreaks = ExcelImageExportPageBreaks.Manual,
                    Gridlines = null,
                    MaxOutputWidth = 120,
                    MaxOutputHeight = 120
                });

            Assert.Equal(2, results.Count);
            Assert.All(results, result => {
                Assert.True(result.Width <= 120);
                Assert.True(result.Height <= 120);
            });
            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.Contains(">Confidential<", svg);
            Assert.Contains(">Draft<", svg);
        }

        [Fact]
        public void ExcelWorksheet_SvgHeaderFooterDoesNotSerializeClippedTextOrOversizedFontNames() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            string visiblePrefix = new string('V', 600);
            string oversizedFont = new string('F', 10000);
            sheet.PageSetup.Header.Left.Text = visiblePrefix + "PLAIN-SECRET-TAIL";
            sheet.PageSetup.Header.Center.Text = "&B" + visiblePrefix + "RICH-SECRET-TAIL";
            sheet.PageSetup.Footer.Right.Text = "&\"" + oversizedFont + ",Bold\"FONT-SECRET-TAIL";

            OfficeImageExportResult result = Assert.Single(sheet.ToImages(
                new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Scope = ExcelImageExportScope.Range, Range = "A1:B2",
                    Gridlines = null
                }));
            string svg = Encoding.UTF8.GetString(result.Bytes);

            Assert.DoesNotContain("PLAIN-SECRET-TAIL", svg, StringComparison.Ordinal);
            Assert.DoesNotContain("RICH-SECRET-TAIL", svg, StringComparison.Ordinal);
            Assert.DoesNotContain("FONT-SECRET-TAIL", svg, StringComparison.Ordinal);
            Assert.DoesNotContain(oversizedFont, svg, StringComparison.Ordinal);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportRendersSupportedHeaderFooterFields() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Text = "Sheet &A";
            sheet.PageSetup.Footer.Right.Text = "Page &[Page] of &N && draft";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:P4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            Assert.Equal(2, results.Count);
            Assert.All(results, result => Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported));
            string firstSvg = Encoding.UTF8.GetString(results[0].Bytes);
            string secondSvg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.Contains(">Sheet Report<", secondSvg);
            Assert.Contains(">Page 1 of 2 &amp; draft<", firstSvg);
            Assert.Contains(">Page 2 of 2 &amp; draft<", secondSvg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportRendersSupportedWorkbookFileFields() {
            string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-HeaderFooterFields");
            Directory.CreateDirectory(directory);
            string filePath = Path.Combine(directory, "FieldWorkbook.xlsx");
            if (File.Exists(filePath)) {
                File.Delete(filePath);
            }

            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Left.Text = "File &F";
            sheet.PageSetup.Header.Right.Text = "Path &[Path]";
            sheet.PageSetup.Footer.Right.Text = "&[File]";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:AZ4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null,
                Content = ExcelImageExportContent.Default | ExcelImageExportContent.HeaderFooterWorkbookPath
            });

            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            string expectedPathPrefix = directory.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
                ? directory
                : directory + Path.DirectorySeparatorChar;
            Assert.DoesNotContain(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.Contains(">File FieldWorkbook.xlsx<", svg);
            Assert.Contains(">FieldWorkbook.xlsx<", svg);
            Assert.Contains(">Path " + expectedPathPrefix, svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportRendersSupportedDateTimeHeaderFooterFields() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            DateTime headerFooterDateTime = new DateTime(2026, 6, 23, 14, 35, 0);
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Left.Text = "Date &D";
            sheet.PageSetup.Header.Center.Text = "Time &[Time]";
            sheet.PageSetup.Footer.Right.Text = "Printed &[Date] &T";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:P4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null,
                HeaderFooterDateTime = headerFooterDateTime
            });

            string expectedDate = headerFooterDateTime.ToString("d", CultureInfo.CurrentCulture);
            string expectedTime = headerFooterDateTime.ToString("t", CultureInfo.CurrentCulture);
            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.DoesNotContain(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.Contains(">Date " + expectedDate + "<", svg);
            Assert.Contains(">Time " + expectedTime + "<", svg);
            Assert.Contains(">Printed " + expectedDate + " " + expectedTime + "<", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportRendersBasicFormattedHeaderFooterText() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Text = "&B&I&UStyled &A";
            sheet.PageSetup.Footer.Right.Text = "Printed &BConfidential";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:P4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.DoesNotContain(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.Contains(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterFormattingApproximation);
            Assert.Contains("font-family=\"Aptos, Arial, sans-serif\"", svg);
            Assert.Contains("font-weight=\"700\"", svg);
            Assert.Contains("font-style=\"italic\"", svg);
            Assert.Contains("text-decoration=\"underline\"", svg);
            Assert.Contains(">Styled Report<", svg);
            Assert.Contains(">Printed ", svg);
            Assert.Contains(">Confidential<", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportRendersColorAndSizeHeaderFooterFormatting() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Text = "&KFF0000&14Red &A";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:P4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.DoesNotContain(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.Contains(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterFormattingApproximation);
            Assert.Contains("font-size=\"14\"", svg);
            Assert.Contains("fill=\"#FF0000\"", svg);
            Assert.Contains(">Red Report<", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportRendersStrikethroughHeaderFooterFormatting() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Text = "&SStrike Header";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:P4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.DoesNotContain(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.Contains(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterFormattingApproximation);
            Assert.Contains("text-decoration=\"line-through\"", svg);
            Assert.Contains("Strike Header", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportRendersFontFamilyHeaderFooterFormatting() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Text = "&\"Aptos,Bold Italic\"Font Header";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:P4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.DoesNotContain(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.Contains(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterFormattingApproximation);
            Assert.Contains("font-family=\"Aptos\"", svg);
            Assert.Contains("font-weight=\"700\"", svg);
            Assert.Contains("font-style=\"italic\"", svg);
            Assert.Contains(">Font Header<", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportReportsUnresolvedHeaderFooterFontFamilyFallback() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Text = "&\"OfficeIMO Missing Header Font,Bold\"Font Header";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:P4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            OfficeImageExportDiagnostic diagnostic = Assert.Single(results[1].Diagnostics, item => item.Code == OfficeImageExportDiagnosticCodes.FontSubstituted && item.Source == "Report!headerFooter");
            Assert.Equal(OfficeImageExportDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.Equal("Report!headerFooter", diagnostic.Source);
            Assert.Contains("OfficeIMO Missing Header Font", diagnostic.Message);
            Assert.Contains(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterFormattingApproximation);
            Assert.Contains("font-family=\"OfficeIMO Missing Header Font\"", Encoding.UTF8.GetString(results[1].Bytes));
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportUsesCallerScopedHeaderFooterFont() {
            OfficeTrueTypeFont? font = OfficeTrueTypeFont.TryLoadDefault(out string? fontPath);
            if (font == null || string.IsNullOrWhiteSpace(fontPath)) return;

            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Text = "&\"OfficeIMO Scoped Header Font,Regular\"Font Header";
            sheet.AddManualRowPageBreak(2, save: false);
            var options = new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            };
            options.Fonts.Add(
                "OfficeIMO Scoped Header Font",
                File.ReadAllBytes(fontPath));

            IReadOnlyList<OfficeImageExportResult> results =
                sheet.ToImages(options.WithFormat(OfficeImageExportFormat.Svg));

            Assert.DoesNotContain(
                results[1].Diagnostics,
                item => item.Code ==
                        OfficeImageExportDiagnosticCodes.FontSubstituted &&
                        item.Source == "Report!headerFooter" &&
                        item.Message.Contains(
                            "OfficeIMO Scoped Header Font",
                            StringComparison.Ordinal));
            Assert.Contains(
                "OfficeIMO Scoped Header Font",
                Encoding.UTF8.GetString(results[1].Bytes));
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportKeepsMalformedHeaderFooterFontFamilyDiagnosed() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Text = "&\"AptosFont Header";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            Assert.Contains(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.DoesNotContain(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterFormattingApproximation);
            Assert.DoesNotContain("Font Header", Encoding.UTF8.GetString(results[1].Bytes));
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportClipsHeaderFooterTextZones() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            DateTime headerFooterDateTime = new DateTime(2026, 6, 23, 14, 35, 0);
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Left.Text = "Date &D";
            sheet.PageSetup.Header.Center.Text = "Time &[Time]";
            sheet.PageSetup.Footer.Right.Text = "Printed &[Date] &T";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:P4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null,
                HeaderFooterDateTime = headerFooterDateTime
            });

            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.DoesNotContain(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.Contains("id=\"xl-header-footer-header-left\"", svg);
            Assert.Contains("id=\"xl-header-footer-header-center\"", svg);
            Assert.Contains("id=\"xl-header-footer-footer-right\"", svg);
            Assert.Contains("clip-path=\"url(#xl-header-footer-header-left)\"", svg);
            Assert.Contains("clip-path=\"url(#xl-header-footer-header-center)\"", svg);
            Assert.Contains("clip-path=\"url(#xl-header-footer-footer-right)\"", svg);
            Assert.Contains(">Date ", svg);
            Assert.Contains(">Time ", svg);
            Assert.Contains(">Printed ", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportRendersFirstEvenAndOddHeaderFooterVariants() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet, rows: 6);
            sheet.PageSetup.Header.Center.Text = "Odd &P";
            sheet.PageSetup.Footer.Right.Text = "Odd Footer";
            sheet.PageSetup.FirstPageHeader.Center.Text = "First &P";
            sheet.PageSetup.FirstPageFooter.Right.Text = "First Footer";
            sheet.PageSetup.EvenPageHeader.Center.Text = "Even &P";
            sheet.PageSetup.EvenPageFooter.Right.Text = "Even Footer";
            sheet.AddManualRowPageBreak(2, save: false);
            sheet.AddManualRowPageBreak(4, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:P6",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            Assert.Equal(3, results.Count);
            Assert.All(results, result => Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported));
            string firstSvg = Encoding.UTF8.GetString(results[0].Bytes);
            string secondSvg = Encoding.UTF8.GetString(results[1].Bytes);
            string thirdSvg = Encoding.UTF8.GetString(results[2].Bytes);
            Assert.Contains(">First 1<", firstSvg);
            Assert.Contains(">First Footer<", firstSvg);
            Assert.DoesNotContain(">Odd 1<", firstSvg);
            Assert.DoesNotContain(">Even 1<", firstSvg);
            Assert.Contains(">Even 2<", secondSvg);
            Assert.Contains(">Even Footer<", secondSvg);
            Assert.DoesNotContain(">Odd 2<", secondSvg);
            Assert.Contains(">Odd 3<", thirdSvg);
            Assert.Contains(">Odd Footer<", thirdSvg);
            Assert.DoesNotContain(">Even 3<", thirdSvg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedPngExportAddsHeaderFooterBands() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Left.Text = "Prepared";
            sheet.PageSetup.Footer.Center.Text = "Internal";
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult composed = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            })[1];
            OfficeImageExportResult bodyOnly = sheet.ToImage(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A3:D4",
                Gridlines = null
            });

            Assert.DoesNotContain(composed.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            OfficeImageInfo composedInfo = OfficeImageReader.Identify(composed.Bytes);
            OfficeImageInfo bodyInfo = OfficeImageReader.Identify(bodyOnly.Bytes);
            Assert.Equal(bodyInfo.Width, composedInfo.Width);
            Assert.True(composedInfo.Height > bodyInfo.Height);
        }

        [Fact]
        public void ExcelWorksheet_SafetyReducedHeaderFooterBandsDoNotOverlapContent() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            for (int row = 3; row <= 4; row++) {
                for (int column = 1; column <= 4; column++) {
                    sheet.Cell(row, column).FillColor(global::OfficeIMO.OfficeColor.Parse("#00FF00"));
                }
            }
            sheet.PageSetup.Header.Left.Text = "Prepared";
            sheet.PageSetup.Footer.Right.Text = "Internal";
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(
                new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Png,
                    Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                    PageBreaks = ExcelImageExportPageBreaks.Manual,
                    Gridlines = null,
                    MaxRasterPixels = 1_000L
                })[1];

            Assert.True((long)result.Width * result.Height <= 1_000L);
            Assert.Contains(
                result.Diagnostics,
                diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.RasterScaleReduced &&
                    diagnostic.Source == "Report!headerFooter");
            Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
            Assert.NotNull(image);
            int footerHeight = Math.Max(
                1,
                (int)Math.Ceiling(28D * result.DpiY / 96D));
            int footerTop = result.Height - footerHeight;
            OfficeColor lastContentPixel = image!.GetPixel(1, footerTop - 1);
            OfficeColor firstFooterPixel = image.GetPixel(1, footerTop);
            Assert.True(
                lastContentPixel.G > 180 &&
                lastContentPixel.R < 80 &&
                lastContentPixel.B < 80);
            Assert.False(
                firstFooterPixel.G > 180 &&
                firstFooterPixel.R < 80 &&
                firstFooterPixel.B < 80);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedImageExportKeepsHeaderFooterInsidePageSetupCanvas() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.PaperSize = ExcelPaperSize.Letter;
            sheet.PageSetup.Header.Center.Text = "Prepared";
            sheet.PageSetup.Footer.Center.Text = "Internal";
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            })[1];

            Assert.Equal(OfficePageSizes.Letter.ToPixelHeight(96D), result.Height);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedImageExportKeepsHeaderFooterInsidePageSetupCanvasWithPrintTitles() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.PaperSize = ExcelPaperSize.Letter;
            sheet.PageSetup.Header.Center.Text = "Prepared";
            sheet.PageSetup.Footer.Center.Text = "Internal";
            sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 1, firstColumn: null, lastColumn: null);
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            })[1];

            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PrintTitlesUnsupported);
            Assert.Equal(OfficePageSizes.Letter.ToPixelHeight(96D), result.Height);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedImageExportRendersSupportedHeaderFooterPngImages() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            byte[] logo = CreateHeaderFooterLogoPng();
            sheet.PageSetup.Header.Center.Image(logo, "image/png", width: OfficeLength.Points(36D), height: OfficeLength.Points(16D));
            sheet.PageSetup.Footer.Right.Image(logo, "image/png", width: OfficeLength.Points(24D), height: OfficeLength.Points(12D));
            sheet.AddManualRowPageBreak(2, save: false);

            var options = new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            };
            OfficeImageExportResult png = sheet.ToImages(options.WithFormat(OfficeImageExportFormat.Png))[1];
            OfficeImageExportResult svg = sheet.ToImages(options.WithFormat(OfficeImageExportFormat.Svg))[1];
            string svgText = Encoding.UTF8.GetString(svg.Bytes);

            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.DoesNotContain(svg.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
            Assert.DoesNotContain(svg.Diagnostics, item => item.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
            Assert.Contains(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterImageApproximation);
            Assert.Contains(svg.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterImageApproximation);
            Assert.Contains("<image", svgText);
            Assert.Contains("data:image/png;base64,", svgText);
            Assert.DoesNotContain("&G", svgText);

            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.NotNull(image);
            Assert.True(CountRedHeaderPixels(image!) >= 30);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedImageExportHonorsHeaderFooterSourceImageBudget() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Image(CreateHeaderFooterLogoPng(), "image/png", width: OfficeLength.Points(36D), height: OfficeLength.Points(16D));
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null,
                MaxTotalSourceImageBytes = 1L
            })[1];
            string svgText = Encoding.UTF8.GetString(result.Bytes);

            Assert.DoesNotContain("data:image/", svgText, StringComparison.Ordinal);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterImageApproximation);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedImageExportSharesSourceImageBudgetWithHeaderFooter() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            byte[] logo = CreateHeaderFooterLogoPng();
            sheet.PageSetup.Header.Center.Image(logo, "image/png", width: OfficeLength.Points(36D), height: OfficeLength.Points(16D));
            sheet.AddImage(1, 1, logo, new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(24),
                Height = OfficeIMO.OfficeLength.Pixels(12),
                Name = "Worksheet logo"
            });
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null,
                MaxTotalSourceImageBytes = logo.LongLength
            })[0];

            Assert.Contains(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterImageApproximation);
            Assert.Contains(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ImageBytesMissing);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedImageExportRendersHeaderFooterBmpImagesThroughSharedDecoder() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Image(CreateHeaderFooterLogoBmp(), "image/bmp", width: OfficeLength.Points(36D), height: OfficeLength.Points(16D));
            sheet.AddManualRowPageBreak(2, save: false);

            var options = new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            };
            OfficeImageExportResult png = sheet.ToImages(options.WithFormat(OfficeImageExportFormat.Png))[1];
            OfficeImageExportResult svg = sheet.ToImages(options.WithFormat(OfficeImageExportFormat.Svg))[1];
            string svgText = Encoding.UTF8.GetString(svg.Bytes);

            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
            Assert.DoesNotContain(svg.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.DoesNotContain(svg.Diagnostics, item => item.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
            Assert.Contains(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterImageApproximation);
            Assert.Contains(svg.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterImageApproximation);
            Assert.Contains("data:image/png;base64,", svgText);
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.NotNull(image);
            Assert.True(CountRedHeaderPixels(image!) >= 30);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedPngExportUsesVisibleHeaderFooterImageFallback() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Image(new byte[] { 0x47, 0x49, 0x46, 0x38, 0x39, 0x61 }, "image/gif", width: OfficeLength.Points(36D), height: OfficeLength.Points(16D));
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            })[1];

            OfficeImageExportDiagnostic diagnostic = Assert.Single(result.Diagnostics, item => item.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
            Assert.Equal(OfficeImageExportDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.Equal("Report!headerFooter:header-center-image", diagnostic.Source);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
            Assert.True(OfficeImageReader.Identify(result.Bytes).Width > 0);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedPngExportUsesCallerCodecForHeaderImage() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Header.Center.Image(new byte[] { 0x47, 0x49, 0x46, 0x38, 0x39, 0x61 }, "image/gif", width: OfficeLength.Points(36D), height: OfficeLength.Points(16D));
            sheet.AddManualRowPageBreak(2, save: false);
            var codec = new HeaderImageCodec();

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null,
                ImageCodec = codec
            })[1];

            Assert.Equal(2, codec.DecodeCalls);
            Assert.Contains(
                result.Diagnostics,
                diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodedByCallerCodec);
            Assert.DoesNotContain(
                result.Diagnostics,
                diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
        }

        private static void FillPageBreakGrid(ExcelSheet sheet, int rows = 4) {
            for (int row = 1; row <= rows; row++) {
                for (int column = 1; column <= 4; column++) {
                    sheet.Cell(row, column).Value(ExcelA1.CellReference(row, column));
                }
            }
        }

        private sealed class HeaderImageCodec : IOfficeRasterImageCodec {
            internal int DecodeCalls { get; private set; }

            public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
                DecodeCalls++;
                image = new OfficeRasterImage(4, 2, OfficeColor.FromRgb(220, 30, 30));
                return true;
            }
        }

        private static byte[] CreateHeaderFooterLogoPng() {
            OfficeRasterImage image = new OfficeRasterImage(24, 12, OfficeColor.Transparent);
            var canvas = new OfficeRasterCanvas(image);
            canvas.FillRectangle(0, 0, 24, 12, OfficeColor.FromRgb(220, 38, 38));
            canvas.FillRectangle(4, 3, 16, 6, OfficeColor.FromRgb(255, 255, 255));
            return OfficePngWriter.Encode(image, OfficePngCompression.Stored);
        }

        private static OfficeRasterImage CreateNoiseImage(int width, int height) {
            var image = new OfficeRasterImage(width, height, OfficeColor.White);
            uint state = 0x6d2b79f5U;
            for (int y = 0; y < image.Height; y++) {
                for (int x = 0; x < image.Width; x++) {
                    state = unchecked(state * 1664525U + 1013904223U);
                    byte red = (byte)(state >> 24);
                    state = unchecked(state * 1664525U + 1013904223U);
                    byte green = (byte)(state >> 24);
                    state = unchecked(state * 1664525U + 1013904223U);
                    byte blue = (byte)(state >> 24);
                    image.SetPixel(x, y, OfficeColor.FromRgb(red, green, blue));
                }
            }

            return image;
        }

        private static byte[] CreateHeaderFooterLogoBmp() {
            OfficeColor red = OfficeColor.FromRgb(220, 38, 38);
            OfficeColor white = OfficeColor.White;
            var pixels = new List<OfficeColor>(24 * 12);
            for (int y = 0; y < 12; y++) {
                for (int x = 0; x < 24; x++) {
                    pixels.Add(x >= 4 && x < 20 && y >= 3 && y < 9 ? white : red);
                }
            }

            return CreateBmp24(24, 12, pixels);
        }

        private static byte[] CreateBmp24(int width, int height, IReadOnlyList<OfficeColor> pixels) {
            int rowStride = ((width * 24) + 31) / 32 * 4;
            int pixelOffset = 54;
            byte[] bytes = new byte[pixelOffset + (rowStride * height)];
            bytes[0] = (byte)'B';
            bytes[1] = (byte)'M';
            WriteInt32LittleEndian(bytes, 2, bytes.Length);
            WriteInt32LittleEndian(bytes, 10, pixelOffset);
            WriteInt32LittleEndian(bytes, 14, 40);
            WriteInt32LittleEndian(bytes, 18, width);
            WriteInt32LittleEndian(bytes, 22, height);
            WriteUInt16LittleEndian(bytes, 26, 1);
            WriteUInt16LittleEndian(bytes, 28, 24);

            for (int y = 0; y < height; y++) {
                int sourceY = height - 1 - y;
                int rowOffset = pixelOffset + (y * rowStride);
                for (int x = 0; x < width; x++) {
                    OfficeColor color = pixels[(sourceY * width) + x];
                    int offset = rowOffset + (x * 3);
                    bytes[offset] = color.B;
                    bytes[offset + 1] = color.G;
                    bytes[offset + 2] = color.R;
                }
            }

            return bytes;
        }

        private static void WriteInt32LittleEndian(byte[] bytes, int offset, int value) {
            bytes[offset] = (byte)value;
            bytes[offset + 1] = (byte)(value >> 8);
            bytes[offset + 2] = (byte)(value >> 16);
            bytes[offset + 3] = (byte)(value >> 24);
        }

        private static void WriteUInt16LittleEndian(byte[] bytes, int offset, int value) {
            bytes[offset] = (byte)value;
            bytes[offset + 1] = (byte)(value >> 8);
        }

        private static int CountRedHeaderPixels(OfficeRasterImage image) {
            int count = 0;
            int maxY = Math.Min(image.Height, 60);
            for (int y = 0; y < maxY; y++) {
                for (int x = 0; x < image.Width; x++) {
                    OfficeColor actual = image.GetPixel(x, y);
                    if (actual.R >= 170 &&
                        actual.G <= 120 &&
                        actual.B <= 120 &&
                        actual.A > 200) {
                        count++;
                    }
                }
            }

            return count;
        }
    }
}
