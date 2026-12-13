using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using System.Text;
using Xunit;
using X = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests {
    public class ExcelImageExportPrintAreaTests {
        [Fact]
        public void ExcelWorksheet_ImageExportUsesPrintAreaWhenRequested() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).Value("Outside");
            sheet.Cell(2, 2).Value("North");
            sheet.Cell(2, 3).Value(10);
            sheet.Cell(3, 2).Value("South");
            sheet.Cell(3, 3).Value(20);
            sheet.PageSetup.PrintArea = "B2:C3";

            ExcelRangeVisualInfo snapshot = sheet.CreateVisualSnapshot(new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.PrintArea,
                Gridlines = null
            });
            OfficeImageExportResult png = sheet.ToImage(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.PrintArea,
                Gridlines = null
            });

            Assert.Equal("B2:C3", snapshot.Range);
            Assert.Equal(new[] { 2, 3 }, snapshot.Rows.Select(row => row.Index).ToArray());
            Assert.Equal(new[] { 2, 3 }, snapshot.Columns.Select(column => column.Index).ToArray());
            Assert.DoesNotContain(snapshot.Cells, cell => cell.Text == "Outside");
            Assert.Contains(snapshot.Cells, cell => cell.Text == "North");
            Assert.Contains(snapshot.Cells, cell => cell.Text == "South");
            Assert.DoesNotContain(snapshot.Diagnostics, diagnostic => diagnostic.Code.StartsWith("excel-print-area-", StringComparison.Ordinal));
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code.StartsWith("excel-print-area-", StringComparison.Ordinal));
            Assert.True(OfficeImageReader.Identify(png.Bytes).Width > 0);
        }

        [Fact]
        public void ExcelWorksheet_ImageShowsTrueAndFalseAsWords() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).Value(true);
            sheet.Cell(1, 2).Value(false);
            sheet.Cell(1, 3).Formula("1=1");
            sheet.Cell(1, 4).Value(1);
            document.Calculate();

            Assert.Equal(new[] { "TRUE", "FALSE", "TRUE", "1" }, sheet.CreateVisualSnapshot().Cells.Select(cell => cell.Text));
        }

        [Fact]
        public void ExcelWorksheet_ImageExportRendersExplicitRangeInsteadOfPrintArea() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).Value("Print");
            sheet.Cell(3, 3).Value("Explicit");
            sheet.PageSetup.PrintArea = "A1:A1";

            ExcelRangeVisualInfo snapshot = sheet.CreateVisualSnapshot(new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.Range, Range = "C3:C3"
            });

            Assert.Equal("C3:C3", snapshot.Range);
            Assert.Single(snapshot.Cells);
            Assert.Equal("Explicit", snapshot.Cells[0].Text);
            Assert.DoesNotContain(snapshot.Diagnostics, diagnostic => diagnostic.Code.StartsWith("excel-print-area-", StringComparison.Ordinal));
        }

        [Fact]
        public void ExcelWorksheet_ImageExportReportsMissingPrintAreaFallback() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).Value("Name");
            sheet.Cell(2, 2).Value("Value");

            OfficeImageExportResult result = sheet.ToImage(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.PrintArea
            });

            OfficeImageExportDiagnostic diagnostic = Assert.Single(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PrintAreaMissing);
            Assert.Equal(OfficeImageExportDiagnosticSeverity.Info, diagnostic.Severity);
            Assert.Equal("Report!_xlnm.Print_Area", diagnostic.Source);
        }

        [Fact]
        public void ExcelWorksheet_ImageExportReportsUnsupportedMultiAreaPrintAreaFallback() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).Value("Used");
                sheet.Cell(2, 2).Value("First");
                sheet.Cell(2, 4).Value("Second");
                document.Save();
            }

            AddMultiAreaPrintArea(filePath);

            using ExcelDocument loaded = ExcelDocument.Load(filePath);
            ExcelSheet loadedSheet = loaded.Sheets[0];
            ExcelRangeVisualInfo snapshot = loadedSheet.CreateVisualSnapshot(new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.PrintArea
            });

            OfficeImageExportDiagnostic diagnostic = Assert.Single(snapshot.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PrintAreaMultipleAreasUnsupported);
            Assert.Equal(OfficeImageExportDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.Equal("Report!_xlnm.Print_Area", diagnostic.Source);
            Assert.Contains(snapshot.Cells, cell => cell.Text == "First");
            Assert.Contains(snapshot.Cells, cell => cell.Text == "Second");
        }

        [Fact]
        public void ExcelWorksheet_ExportImagesSplitsMultiAreaPrintAreaIntoImageResults() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).Value("Used");
                sheet.Cell(2, 2).Value("First");
                sheet.Cell(2, 4).Value("Second");
                document.Save();
            }

            AddMultiAreaPrintArea(filePath);

            using ExcelDocument loaded = ExcelDocument.Load(filePath);
            ExcelSheet loadedSheet = loaded.Sheets[0];
            IReadOnlyList<OfficeImageExportResult> results = loadedSheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.PrintArea,
                Gridlines = null
            });
            Assert.Equal(2, results.Count);
            Assert.Equal(new int?[] { 0, 1 }, results.Select(result => result.SequenceIndex));
            Assert.All(results, result => Assert.Equal(2, result.SequenceCount));
            Assert.Equal("Report!B2:B2", results[0].Source);
            Assert.Equal("Report!D2:D2", results[1].Source);
            Assert.All(results, result => {
                OfficeImageExportDiagnostic diagnostic = Assert.Single(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PrintAreaMultipleAreasSplit);
                Assert.Equal(OfficeImageExportDiagnosticSeverity.Info, diagnostic.Severity);
                Assert.Equal("Report!_xlnm.Print_Area", diagnostic.Source);
                Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PrintAreaMultipleAreasUnsupported);
                Assert.True(OfficeImageReader.Identify(result.Bytes).Width > 0);
            });
        }

        [Fact]
        public void ExcelWorksheet_ManualPageBreakBudgetAlsoBoundsUnsplitPrintAreas() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(2, 2).Value("First");
                sheet.Cell(2, 4).Value("Second");
                document.Save();
            }

            AddMultiAreaPrintArea(filePath);

            using ExcelDocument loaded = ExcelDocument.Load(filePath);
            ExcelSheet loadedSheet = loaded.Sheets[0];
            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                loadedSheet.ToImages(new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Scope = ExcelImageExportScope.PrintArea,
                    PageBreaks = ExcelImageExportPageBreaks.Manual,
                    MaxPageBreakImages = 1
                }));

            Assert.Contains("aggregate result limit", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void ExcelWorksheet_PrintAreaResultBudgetWinsBeforeUnboundedNormalization() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Report").Cell(1, 1).Value("safe");
                document.Save();
            }

            string printArea = string.Join(",", Enumerable.Range(1, 1_000)
                .Select(row => "'Report'!$A$" + row + ":$A$" + row)) + ",not-a-range";
            SetPrintAreaDefinition(filePath, printArea);

            using ExcelDocument loaded = ExcelDocument.Load(filePath);
            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                loaded.Sheets[0].ToImages(new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Scope = ExcelImageExportScope.PrintArea,
                    PageBreaks = ExcelImageExportPageBreaks.Manual,
                    MaxPageBreakImages = 2
                }));

            Assert.Contains("aggregate result limit of 2", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void ExcelWorkbook_ImageExportCanUseWorksheetPrintAreas() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet summary = document.AddSheet("Summary");
            summary.Cell(1, 1).Value("Print");
            summary.Cell(4, 4).Value("Outside");
            ExcelSheet details = document.AddSheet("Details");
            details.Cell(1, 1).Value("No print area");
            summary.PageSetup.PrintArea = "A1:A1";
            Assert.Equal("$A$1", summary.PageSetup.PrintArea);
            OfficeImageExportResult directSummary = summary.ToImage(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.PrintArea
            });
            Assert.Equal("Summary!A1:A1", directSummary.Source);

            IReadOnlyList<OfficeImageExportResult> results = document.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.PrintArea
            });

            Assert.Equal(2, results.Count);
            Assert.Equal("Summary!A1:A1", results[0].Source);
            Assert.DoesNotContain(results[0].Diagnostics, diagnostic => diagnostic.Code.StartsWith("excel-print-area-", StringComparison.Ordinal));
            Assert.Equal("Details!A1:A1", results[1].Source);
            OfficeImageExportDiagnostic diagnostic = Assert.Single(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PrintAreaMissing);
            Assert.Equal("Details!_xlnm.Print_Area", diagnostic.Source);
        }

        [Fact]
        public void ExcelWorkbook_SaveAsImagesKeepsMultiAreaPrintAreaOutputsDistinct() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(2, 2).Value("First");
                sheet.Cell(2, 4).Value("Second");
                document.Save();
            }

            AddMultiAreaPrintArea(filePath);

            string folderPath = Path.Combine(Path.GetTempPath(), "OfficeIMO.Excel.Images." + Guid.NewGuid().ToString("N"));
            using ExcelDocument loaded = ExcelDocument.Load(filePath);
            OfficeIMO.OfficeConversionReport results = loaded.SaveAsImages(folderPath, new ExcelImageExportOptions {
                Scope = ExcelImageExportScope.PrintArea,
                Gridlines = null
            });

            Assert.Equal(2, results.ItemsWritten);
            Assert.True(File.Exists(Path.Combine(folderPath, "Report.png")));
            Assert.True(File.Exists(Path.Combine(folderPath, "Report-2.png")));
        }

        [Fact]
        public void ExcelWorkbook_SaveAsImagesKeepsGeneratedFileNamesUniqueWhenSheetNamesOverlapPageSuffixes() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet report = document.AddSheet("Report");
            FillPageBreakGrid(report);
            report.AddManualRowPageBreak(2, save: false);
            ExcelSheet reportTwo = document.AddSheet("Report-2");
            reportTwo.Cell(1, 1).Value("Overlapping sheet name");

            string folderPath = Path.Combine(Path.GetTempPath(), "OfficeIMO.Excel.Images." + Guid.NewGuid().ToString("N"));
            OfficeIMO.OfficeConversionReport results = document.SaveAsImages(folderPath, new ExcelImageExportOptions {
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            string[] fileNames = Directory.GetFiles(folderPath, "*.png")
                .Select(file => Path.GetFileName(file)!)
                .OrderBy(fileName => fileName, StringComparer.OrdinalIgnoreCase)
                .ToArray();
            Assert.Equal(3, results.ItemsWritten);
            Assert.Equal(3, fileNames.Distinct(StringComparer.OrdinalIgnoreCase).Count());
            Assert.Contains("Report.png", fileNames);
            Assert.Contains("Report-2.png", fileNames);
            Assert.Contains("Report-2-2.png", fileNames);
        }

        [Fact]
        public void ExcelWorksheet_ExportImagesSplitsRangeByManualPageBreaks() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.AddManualRowPageBreak(2, save: false);
            sheet.AddManualColumnPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            Assert.Equal(new[] {
                "Report!A1:B2",
                "Report!A3:B4",
                "Report!C1:D2",
                "Report!C3:D4"
            }, results.Select(result => result.Source).ToArray());
            Assert.All(results, result => {
                OfficeImageExportDiagnostic diagnostic = Assert.Single(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ManualPageBreaksSplit);
                Assert.Equal(OfficeImageExportDiagnosticSeverity.Info, diagnostic.Severity);
                Assert.Equal("Report!A1:D4", diagnostic.Source);
                Assert.True(OfficeImageReader.Identify(result.Bytes).Width > 0);
            });
        }

        [Fact]
        public void ExcelWorksheet_ExportImageReportsManualPageBreaksNeedMultiOutputPath() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImage(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            Assert.Equal("Report!A1:D4", result.Source);
            OfficeImageExportDiagnostic diagnostic = Assert.Single(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ManualPageBreaksSingleImageUnsupported);
            Assert.Equal(OfficeImageExportDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.Equal("Report!A1:D4", diagnostic.Source);
        }

        [Fact]
        public void ExcelWorkbook_ExportImagesForwardsManualPageBreakSplittingAndPageOrder() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.AddManualRowPageBreak(2, save: false);
            sheet.AddManualColumnPageBreak(2, save: false);
            sheet.PageSetup.PageOrder = ExcelPageOrder.OverThenDown;

            IReadOnlyList<OfficeImageExportResult> results = document.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                PageSelector = OfficePageSelector.Parse("Report"),
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            Assert.Equal(new[] {
                "Report!A1:B2",
                "Report!C1:D2",
                "Report!A3:B4",
                "Report!C3:D4"
            }, results.Select(result => result.Source).ToArray());
            Assert.All(results, result => Assert.Contains(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ManualPageBreaksSplit));
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedImageExportReportsRemainingPageChromeDiagnostics() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 1, firstColumn: null, lastColumn: null);
            sheet.PageSetup.Orientation = OfficePageOrientation.Landscape;
            sheet.PageSetup.FitToWidth = 2; sheet.PageSetup.FitToHeight = 1;
            sheet.PageSetup.Header.Center.Text = "Confidential";
            sheet.PageSetup.Footer.Right.Text = "Printed &BConfidential";
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            Assert.Equal(2, results.Count);
            Assert.All(results, result => {
                Assert.DoesNotContain(result.Diagnostics, item =>
                    item.Code == ExcelImageExportDiagnosticCodes.PrintTitlesUnsupported);
                Assert.Contains(result.Diagnostics, item =>
                    item.Code == ExcelImageExportDiagnosticCodes.PageSetupUnsupported &&
                    item.Source == "Report!pageSetup");
                Assert.DoesNotContain(result.Diagnostics, item =>
                    item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported);
                Assert.Contains(result.Diagnostics, item =>
                    item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterFormattingApproximation &&
                    item.Source == "Report!headerFooter");
                Assert.Contains(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ManualPageBreaksSplit);
                Assert.True(OfficeImageReader.Identify(result.Bytes).Width > 0);
            });
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedPngExportAppliesPageSetupCanvasForManualScale() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Orientation = OfficePageOrientation.Landscape;
            sheet.PageSetup.Margins(OfficeLength.Inches(0.5D), OfficeLength.Inches(0.5D), OfficeLength.Inches(0.5D), OfficeLength.Inches(0.5D));
            sheet.PageSetup.Scale = 50;
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            })[1];

            OfficeImageInfo info = OfficeImageReader.Identify(result.Bytes);
            Assert.Equal(1056, info.Width);
            Assert.Equal(816, info.Height);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupUnsupported);
            Assert.Contains(result.Diagnostics, item =>
                item.Code == ExcelImageExportDiagnosticCodes.PageSetupPaperSizeDefaulted &&
                item.Source == "Report!pageSetup");
            Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
            Assert.NotNull(image);
            (int x, int y) = FindFirstNonWhitePixel(image!);
            Assert.InRange(x, 48, 180);
            Assert.InRange(y, 48, 140);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportAppliesPageSetupCanvasForManualScale() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Margins(OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.5D), OfficeLength.Inches(0.5D));
            sheet.PageSetup.Scale = 75;
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            })[1];

            string svg = Encoding.UTF8.GetString(result.Bytes);
            Assert.Equal(816, result.Width);
            Assert.Equal(1056, result.Height);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupUnsupported);
            Assert.Contains(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupPaperSizeDefaulted);
            Assert.Contains("width=\"816\"", svg);
            Assert.Contains("height=\"1056\"", svg);
            Assert.Contains("<svg x=\"24\" y=\"48\"", svg);
            Assert.Contains("transform=\"scale(0.75)\"", svg);
            Assert.Contains(">A3<", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportAppliesFitToWidthScaling() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            for (int column = 1; column <= 4; column++) {
                sheet.ColumnWidth(column, ExcelColumnWidth.Characters(40D));
            }

            sheet.PageSetup.Margins(OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D));
            sheet.PageSetup.FitToWidth = 1; sheet.PageSetup.FitToHeight = 0; sheet.PageSetup.PaperSize = ExcelPaperSize.Letter;
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            })[1];

            string svg = Encoding.UTF8.GetString(result.Bytes);
            Assert.Equal(816, result.Width);
            Assert.Equal(1056, result.Height);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupUnsupported);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupPaperSizeDefaulted);
            Assert.Contains("<svg x=\"24\" y=\"24\" width=\"768\"", svg);
            Assert.Contains(">A3<", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedPngExportAppliesFitToWidthScaling() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.Cell(3, 4).FillColor(global::OfficeIMO.OfficeColor.Parse("#00FF00"));
            for (int column = 1; column <= 4; column++) {
                sheet.ColumnWidth(column, ExcelColumnWidth.Characters(40D));
            }

            sheet.PageSetup.Margins(OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D));
            sheet.PageSetup.FitToWidth = 1; sheet.PageSetup.FitToHeight = 0; sheet.PageSetup.PaperSize = ExcelPaperSize.Letter;
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            })[1];

            Assert.Equal(816, result.Width);
            Assert.Equal(1056, result.Height);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupUnsupported);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupPaperSizeDefaulted);
            Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
            Assert.NotNull(image);
            OfficeColor fitPixel = image!.GetPixel(760, 30);
            Assert.True(fitPixel.G > 180 && fitPixel.R < 80 && fitPixel.B < 80, "Expected the far-right filled cell to be visible after fit-to-width scaling.");
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportAppliesFitToHeightScaling() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.RowHeight(3, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(800D)));
            sheet.RowHeight(4, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(800D)));
            sheet.PageSetup.Margins(OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D));
            sheet.PageSetup.FitToWidth = 0; sheet.PageSetup.FitToHeight = 1; sheet.PageSetup.PaperSize = ExcelPaperSize.Letter;
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            })[1];

            string svg = Encoding.UTF8.GetString(result.Bytes);
            Assert.Equal(816, result.Width);
            Assert.Equal(1056, result.Height);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupUnsupported);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupPaperSizeDefaulted);
            Assert.Contains("<svg x=\"24\" y=\"24\"", svg);
            Assert.Contains("height=\"1008\"", svg);
            Assert.Contains(">A3<", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedPngExportAppliesConfiguredPaperSize() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Margins(OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.5D), OfficeLength.Inches(0.5D));
            sheet.PageSetup.Scale = 100; sheet.PageSetup.PaperSize = ExcelPaperSize.A4;
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Png,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            })[1];

            OfficeImageInfo info = OfficeImageReader.Identify(result.Bytes);
            Assert.Equal(794, info.Width);
            Assert.Equal(1123, info.Height);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupPaperSizeDefaulted);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupPaperSizeUnsupported);
            Assert.True(OfficePngReader.TryDecode(result.Bytes, out OfficeRasterImage? image));
            Assert.NotNull(image);
            (int x, int y) = FindFirstNonWhitePixel(image!);
            Assert.InRange(x, 24, 120);
            Assert.InRange(y, 48, 140);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportAppliesLandscapePaperSize() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.Orientation = OfficePageOrientation.Landscape;
            sheet.PageSetup.Margins(OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D));
            sheet.PageSetup.Scale = 100; sheet.PageSetup.PaperSize = ExcelPaperSize.Legal;
            sheet.AddManualRowPageBreak(2, save: false);

            OfficeImageExportResult result = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            })[1];

            string svg = Encoding.UTF8.GetString(result.Bytes);
            Assert.Equal(1344, result.Width);
            Assert.Equal(816, result.Height);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupPaperSizeDefaulted);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupPaperSizeUnsupported);
            Assert.Contains("width=\"1344\"", svg);
            Assert.Contains("height=\"816\"", svg);
            Assert.Contains("<svg x=\"24\" y=\"24\"", svg);
            Assert.Contains(">A3<", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedPngExportDiagnosesUnsupportedPaperSizeCode() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Report");
                FillPageBreakGrid(sheet);
                sheet.PageSetup.Margins(OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D), OfficeLength.Inches(0.25D));
                sheet.PageSetup.Scale = 100;
                sheet.AddManualRowPageBreak(2, save: false);
                document.Save();
            }

            SetFirstWorksheetPaperSizeCode(filePath, 999U);

            OfficeImageExportResult result;
            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly })) {
                ExcelSheet sheet = document.GetSheet("Report");
                result = sheet.ToImages(new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Png,
                    Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                    PageBreaks = ExcelImageExportPageBreaks.Manual,
                    Gridlines = null
                })[1];
            }

            OfficeImageInfo info = OfficeImageReader.Identify(result.Bytes);
            Assert.Equal(816, info.Width);
            Assert.Equal(1056, info.Height);
            Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PageSetupPaperSizeDefaulted);
            Assert.Contains(result.Diagnostics, item =>
                item.Code == ExcelImageExportDiagnosticCodes.PageSetupPaperSizeUnsupported &&
                item.Source == "Report!pageSetup");
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgExportRepeatsPrintTitleRows() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 1, firstColumn: null, lastColumn: null);
            sheet.AddManualRowPageBreak(2, save: false);

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(new ExcelImageExportOptions {
                Format = OfficeImageExportFormat.Svg,
                Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                PageBreaks = ExcelImageExportPageBreaks.Manual,
                Gridlines = null
            });

            Assert.Equal(2, results.Count);
            Assert.Equal("Report!A3:D4", results[1].Source);
            Assert.DoesNotContain(results[1].Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.PrintTitlesUnsupported);
            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.Contains(">A1<", svg);
            Assert.Contains(">A3<", svg);
        }

        [Fact]
        public void ExcelWorksheet_PageSlicedSvgFitAppliesAfterPrintTitlesAndPageCanvasComposition() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Report");
            FillPageBreakGrid(sheet);
            sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 1, firstColumn: null, lastColumn: null);
            sheet.AddManualRowPageBreak(2, save: false);
            sheet.PageSetup.Scale = 100; sheet.PageSetup.PaperSize = ExcelPaperSize.Letter;

            IReadOnlyList<OfficeImageExportResult> results = sheet.ToImages(
                new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                    PageBreaks = ExcelImageExportPageBreaks.Manual,
                    Gridlines = null,
                    MaxOutputWidth = 180,
                    MaxOutputHeight = 180
                });

            Assert.Equal(2, results.Count);
            Assert.All(results, result => {
                Assert.True(result.Width <= 180);
                Assert.True(result.Height <= 180);
                OfficeImageInfo info = OfficeImageReader.Identify(result.Bytes);
                Assert.Equal(result.Width, info.Width);
                Assert.Equal(result.Height, info.Height);
            });
            string svg = Encoding.UTF8.GetString(results[1].Bytes);
            Assert.Contains(">A1<", svg);
            Assert.Contains(">A3<", svg);
        }

        private static void FillPageBreakGrid(ExcelSheet sheet) {
            for (int row = 1; row <= 4; row++) {
                for (int column = 1; column <= 4; column++) {
                    sheet.Cell(row, column).Value(ExcelA1.CellReference(row, column));
                }
            }
        }

        private static (int X, int Y) FindFirstNonWhitePixel(OfficeRasterImage image) {
            int left = image.Width, top = image.Height;
            for (int y = 0; y < image.Height; y++) {
                for (int x = 0; x < image.Width; x++) {
                    OfficeColor pixel = image.GetPixel(x, y);
                    if (pixel.A > 0 && (pixel.R < 245 || pixel.G < 245 || pixel.B < 245)) {
                        left = Math.Min(left, x);
                        top = Math.Min(top, y);
                    }
                }
            }

            if (left == image.Width) throw new InvalidOperationException("Expected at least one visible non-white pixel.");
            return (left, top);
        }

        private static void SetFirstWorksheetPaperSizeCode(string filePath, uint paperSizeCode) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
            X.Worksheet worksheet = worksheetPart.Worksheet;
            X.PageSetup? pageSetup = worksheet.GetFirstChild<X.PageSetup>();
            if (pageSetup == null) {
                pageSetup = new X.PageSetup();
                worksheet.Append(pageSetup);
            }

            pageSetup.PaperSize = paperSizeCode;
            worksheet.Save();
        }

        private static void AddMultiAreaPrintArea(string filePath) {
            SetPrintAreaDefinition(filePath, "'Report'!$B$2:$B$2,'Report'!$D$2:$D$2");
        }

        private static void SetPrintAreaDefinition(string filePath, string definition) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            WorkbookPart? workbookPart = spreadsheet.WorkbookPart;
            Assert.NotNull(workbookPart);
            X.Workbook? workbook = workbookPart!.Workbook;
            Assert.NotNull(workbook);
            workbook!.DefinedNames ??= new X.DefinedNames();
            workbook.DefinedNames.Elements<X.DefinedName>()
                .Where(name => string.Equals(name.Name?.Value, "_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase))
                .ToList()
                .ForEach(name => name.Remove());
            workbook.DefinedNames.Append(new X.DefinedName {
                Name = "_xlnm.Print_Area",
                LocalSheetId = 0U,
                Text = definition
            });
            workbook.Save();
        }
    }
}
