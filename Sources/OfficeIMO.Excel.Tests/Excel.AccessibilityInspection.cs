using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public class ExcelAccessibilityInspectionTests {
        [Fact]
        public void WellFormedWorkbookPassesTheStrictProfile() {
            using ExcelDocument document = ExcelDocument.Create();
            document.Properties.Title = "Quarterly budget";
            ExcelSheet sheet = document.AddSheet("Budget");
            WriteBlock(sheet, firstRow: 1, rows: 3, columns: 2);
            sheet.AddTable("A1:B3", hasHeader: true, name: "BudgetTable");
            sheet.AddImage(5, 1, Png(), new ExcelImageOptions { ContentType = "image/png" }).AltText("Company logo");
            sheet.AddImage(5, 3, Png(), new ExcelImageOptions { ContentType = "image/png" }).Decorative();
            sheet.SetHyperlink("C1", new Uri("https://officeimo.com"), new OfficeIMO.Excel.ExcelHyperlinkOptions { Display = "OfficeIMO documentation" });

            OfficeAccessibilityReport report = document.InspectAccessibility(ExcelAccessibilityOptions.ForProfile(OfficeAccessibilityPolicyProfile.Strict));

            Assert.Equal("Excel", report.Format);
            Assert.Empty(report.Findings);
        }

        [Fact]
        public void PicturesAndChartsNeedAlternativeTextUnlessDecorative() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Value");
            ExcelImage picture = sheet.AddImage(2, 2, Png(), new ExcelImageOptions { ContentType = "image/png" });
            ExcelChart chart = sheet.AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" },
                new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) }), new ExcelChartOptions { Row = 6, Column = 4 });

            List<OfficeAccessibilityFinding> missing = Findings(document, OfficeDiagnosticCodes.AccessibilityMissingAlternativeText);
            Assert.Equal(2, missing.Count);
            Assert.All(missing, finding => Assert.Equal(OfficeDiagnosticSeverity.Error, finding.Severity));
            Assert.Contains(missing, finding => finding.Location == "Data!B2" && finding.Message.Contains("picture") && finding.ObjectName == picture.Name);
            Assert.Contains(missing, finding => finding.Location == "Data!D6" && finding.Message.Contains("chart") && finding.LocationIndex == 0);

            picture.Decorative();
            chart.AltText("Sales rose from 1 to 2.");
            Assert.True(picture.Decorative);
            Assert.Equal("Sales rose from 1 to 2.", chart.AltText);
            Assert.Empty(Findings(document, OfficeDiagnosticCodes.AccessibilityMissingAlternativeText));

            chart.Decorative = true;
            Assert.True(chart.Decorative);
            Assert.Equal(string.Empty, chart.AltText);
            Assert.Empty(Findings(document, OfficeDiagnosticCodes.AccessibilityMissingAlternativeText));
        }

        [Fact]
        public void DecorativeFlagSurvivesSaveAndReload() {
            using var stream = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create(stream)) {
                document.AddSheet("Data").AddImage(1, 1, Png(), new ExcelImageOptions { ContentType = "image/png" }).Decorative();
                document.Save();
            }
            stream.Position = 0;
            using ExcelDocument reloaded = ExcelDocument.Load(stream);
            Assert.True(reloaded.Sheets[0].Images.Single().Decorative);
            Assert.Empty(Findings(reloaded, OfficeDiagnosticCodes.AccessibilityMissingAlternativeText));
        }

        [Fact]
        public void TablesWithoutHeaderRowAreErrors() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            WriteBlock(sheet, firstRow: 1, rows: 3, columns: 2);
            WriteBlock(sheet, firstRow: 1, rows: 3, columns: 2, firstColumn: 4);
            sheet.AddTable("A1:B3", hasHeader: false, name: "NoHeader");
            sheet.AddTable("D1:E3", hasHeader: true, name: "WithHeader");

            OfficeAccessibilityFinding finding = Assert.Single(Findings(document, OfficeDiagnosticCodes.AccessibilityMissingTableHeader));
            Assert.Equal(OfficeDiagnosticSeverity.Error, finding.Severity);
            Assert.Equal("Data!A1:B3", finding.Location);
            Assert.Equal("NoHeader", finding.ObjectName);
        }

        [Fact]
        public void MergedCellsAreStructuralWarningsAndStrictErrors() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Heading");
            sheet.Range("A1:C1").Merge();

            OfficeAccessibilityFinding finding = Assert.Single(Findings(document, OfficeDiagnosticCodes.AccessibilityMergedCells));
            Assert.Equal(OfficeDiagnosticSeverity.Warning, finding.Severity);
            Assert.Equal("Data!A1:C1", finding.Location);
            Assert.Equal(OfficeDiagnosticSeverity.Error,
                Assert.Single(Findings(document, OfficeDiagnosticCodes.AccessibilityMergedCells, OfficeAccessibilityPolicyProfile.Strict)).Severity);
            Assert.Empty(Findings(document, OfficeDiagnosticCodes.AccessibilityMergedCells, options: new ExcelAccessibilityOptions { CheckMergedCells = false }));
        }

        [Fact]
        public void DefaultSheetNamesAreReportedOnlyForSheetsWithContent() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Sheet1").Cell(1, 1).Value("Data");
            document.AddSheet("Arkusz2").Cell(1, 1).Value("Dane");
            document.AddSheet("Sheet3");
            document.AddSheet("Sheet names").Cell(1, 1).Value("Named");

            List<OfficeAccessibilityFinding> findings = Findings(document, OfficeDiagnosticCodes.AccessibilityDefaultSheetName);
            Assert.Equal(new[] { "Sheet1", "Arkusz2" }, findings.Select(finding => finding.Location));
            Assert.Equal(new int?[] { 0, 1 }, findings.Select(finding => finding.LocationIndex));
        }

        [Fact]
        public void HiddenSheetsWithContentAreReported() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Visible").Cell(1, 1).Value("Shown");
            ExcelSheet hidden = document.AddSheet("Lookups");
            hidden.Cell(1, 1).Value("Secret");
            hidden.Hidden(true);
            ExcelSheet veryHidden = document.AddSheet("Calc");
            veryHidden.Cell(1, 1).Value(42);
            veryHidden.VeryHidden(true);
            document.AddSheet("Empty").Hidden(true);

            List<OfficeAccessibilityFinding> findings = Findings(document, OfficeDiagnosticCodes.AccessibilityHiddenSheetContent);
            Assert.Equal(new[] { "Lookups", "Calc" }, findings.Select(finding => finding.Location));
            Assert.Contains("very hidden", findings[1].Message);
        }

        [Fact]
        public void HyperlinkCellsNeedMeaningfulText() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Links");
            sheet.SetHyperlink("A1", new Uri("https://officeimo.com"), new OfficeIMO.Excel.ExcelHyperlinkOptions { Display = "click here" });
            sheet.SetHyperlink("A2", new Uri("https://officeimo.com/docs"), new OfficeIMO.Excel.ExcelHyperlinkOptions { Display = "https://officeimo.com/docs" });
            sheet.SetHyperlink("A3", new Uri("https://officeimo.com/guide"), new OfficeIMO.Excel.ExcelHyperlinkOptions { Display = "Excel accessibility guide" });

            List<OfficeAccessibilityFinding> findings = Findings(document, OfficeDiagnosticCodes.AccessibilityUnclearLinkLabel);
            Assert.Equal(new[] { "Links!A1", "Links!A2" }, findings.Select(finding => finding.Location));
            Assert.All(findings, finding => Assert.Equal(OfficeDiagnosticSeverity.Error, finding.Severity));
        }

        [Fact]
        public void HyperlinkFormulasAreCheckedByTheirVisibleLabel() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Links");
            sheet.Cell(1, 1).Formula("HYPERLINK(\"https://officeimo.com\",\"click here\")");
            sheet.Cell(2, 1).Formula("HYPERLINK(\"https://officeimo.com/docs\")");
            sheet.Cell(3, 1).Formula("HYPERLINK(\"https://officeimo.com/guide\",\"Excel accessibility guide\")");

            List<OfficeAccessibilityFinding> findings = Findings(document, OfficeDiagnosticCodes.AccessibilityUnclearLinkLabel);
            Assert.Equal(new[] { "Links!A1", "Links!A2" }, findings.Select(finding => finding.Location));
        }

        [Fact]
        public void HyperlinkCellsPastTheCellLimitAreNotReportedAsEmpty() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Links");
            sheet.SetHyperlink("A1", new Uri("https://officeimo.com"), new OfficeIMO.Excel.ExcelHyperlinkOptions { Display = "click here" });
            sheet.SetHyperlink("A2", new Uri("https://officeimo.com/docs"), new OfficeIMO.Excel.ExcelHyperlinkOptions { Display = "click here" });

            List<OfficeAccessibilityFinding> findings = Findings(document, OfficeDiagnosticCodes.AccessibilityUnclearLinkLabel,
                options: new ExcelAccessibilityOptions { MaxCellCount = 1 });
            Assert.Equal("Links!A1", Assert.Single(findings).Location);
        }

        [Fact]
        public void HyperlinkRangesCheckEveryLinkedCellAndAbsentCellsAreEmpty() {
            using ExcelDocument created = ExcelDocument.Create();
            ExcelSheet sheet = created.AddSheet("Links");
            sheet.SetHyperlink("A1", new Uri("https://officeimo.com"), new OfficeIMO.Excel.ExcelHyperlinkOptions { Display = "Documentation" });
            sheet.Cell(2, 1).Value("click here");
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                DocumentFormat.OpenXml.Spreadsheet.Hyperlinks links = package.WorkbookPart!.WorksheetParts.Single().Worksheet!
                    .GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Hyperlinks>()!;
                links.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Hyperlink>()!.Reference = "A1:A2";
                links.Append(new DocumentFormat.OpenXml.Spreadsheet.Hyperlink { Reference = "C7", Location = "Links!A1" });
            });

            List<OfficeAccessibilityFinding> findings = Findings(document, OfficeDiagnosticCodes.AccessibilityUnclearLinkLabel);
            Assert.Equal(new[] { "Links!A2", "Links!C7" }, findings.Select(finding => finding.Location));
            Assert.Contains("no visible text", findings[1].Message);

            List<OfficeAccessibilityFinding> truncated = Findings(document, OfficeDiagnosticCodes.AccessibilityUnclearLinkLabel,
                options: new ExcelAccessibilityOptions { MaxCellCount = 1 });
            Assert.Empty(truncated);
        }

        [Fact]
        public void SheetsWithOnlyDrawingsCountAsContent() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Visible").Cell(1, 1).Value("Shown");
            ExcelSheet drawingOnly = document.AddSheet("Sheet1");
            drawingOnly.AddImage(2, 2, Png(), new ExcelImageOptions { ContentType = "image/png" }).Decorative();
            drawingOnly.Hidden(true);

            Assert.Equal("Sheet1", Assert.Single(Findings(document, OfficeDiagnosticCodes.AccessibilityHiddenSheetContent)).Location);
            Assert.Equal("Sheet1", Assert.Single(Findings(document, OfficeDiagnosticCodes.AccessibilityDefaultSheetName)).Location);
        }

        [Fact]
        public void RichTextRunsAreMeasuredWithTheirOwnColour() {
            string path = Path.Combine(Path.GetTempPath(), "officeimo-accessibility-runs-" + Guid.NewGuid().ToString("N") + ".xlsx");
            try {
                using (ExcelDocument document = ExcelDocument.Create(path)) {
                    ExcelSheet sheet = document.AddSheet("Runs");
                    sheet.Cell(1, 1).Value("Plain");
                    document.Save();
                }
                using (var package = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(path, true)) {
                    var sheetData = package.WorkbookPart!.WorksheetParts.First().Worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetData>()!;
                    var row = sheetData.Elements<DocumentFormat.OpenXml.Spreadsheet.Row>().First();
                    var cell = new DocumentFormat.OpenXml.Spreadsheet.Cell { CellReference = "B1", DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString };
                    var inline = new DocumentFormat.OpenXml.Spreadsheet.InlineString();
                    inline.Append(new DocumentFormat.OpenXml.Spreadsheet.Run(new DocumentFormat.OpenXml.Spreadsheet.Text("Visible ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }));
                    inline.Append(new DocumentFormat.OpenXml.Spreadsheet.Run(
                        new DocumentFormat.OpenXml.Spreadsheet.RunProperties(new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "FFFFFFFF" }),
                        new DocumentFormat.OpenXml.Spreadsheet.Text("hidden")));
                    cell.Append(inline);
                    row.Append(cell);
                    package.Save();
                }
                using ExcelDocument loaded = ExcelDocument.Load(path);
                OfficeAccessibilityFinding finding = Assert.Single(Findings(loaded, OfficeDiagnosticCodes.AccessibilityLowContrast));
                Assert.Equal("Runs!B1", finding.Location);
                Assert.Equal(1D, finding.MeasuredValue!.Value, 2);
            } finally {
                File.Delete(path);
            }
        }

        [Fact]
        public void LowContrastCellsAreGroupedByFormatting() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Colors");
            for (int row = 1; row <= 3; row++) {
                sheet.Cell(row, 1).Value("Pale").FontColor(OfficeColor.FromRgb(0xCC, 0xCC, 0xCC)).FillColor(OfficeColor.White);
            }
            sheet.Cell(1, 2).Value("Readable").FontColor(OfficeColor.FromRgb(0x33, 0x33, 0x33)).FillColor(OfficeColor.White);
            // #949494 on white is about 3.03:1: too low for normal text, enough for large bold text.
            sheet.Cell(1, 3).Value("Large").FontColor(OfficeColor.FromRgb(0x94, 0x94, 0x94)).Bold().FontSize(OfficeLength.Points(14));
            sheet.Cell(2, 3).Value("Small").FontColor(OfficeColor.FromRgb(0x94, 0x94, 0x94));

            List<OfficeAccessibilityFinding> findings = Findings(document, OfficeDiagnosticCodes.AccessibilityLowContrast);
            Assert.Equal(2, findings.Count);
            OfficeAccessibilityFinding pale = Assert.Single(findings, finding => finding.Location == "Colors!A1");
            Assert.StartsWith("3 cells", pale.Message);
            Assert.Equal(4.5D, pale.RequiredValue);
            Assert.True(pale.MeasuredValue < 2D);
            OfficeAccessibilityFinding small = Assert.Single(findings, finding => finding.Location == "Colors!C2");
            Assert.Equal(4.5D, small.RequiredValue);
        }

        [Fact]
        public void BlankRowsAndColumnsInsideDataAreHeuristicWarnings() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet spaced = document.AddSheet("Spaced");
            WriteBlock(spaced, firstRow: 1, rows: 2, columns: 2);
            WriteBlock(spaced, firstRow: 5, rows: 2, columns: 2);
            spaced.Cell(1, 4).Value("Notes");
            ExcelSheet compact = document.AddSheet("Compact");
            WriteBlock(compact, firstRow: 1, rows: 4, columns: 3);

            List<OfficeAccessibilityFinding> findings = Findings(document, OfficeDiagnosticCodes.AccessibilityBlankCellLayout);
            Assert.Equal(new[] { "Spaced!A3:D4", "Spaced!C1:C6" }, findings.Select(finding => finding.Location));
            Assert.All(findings, finding => {
                Assert.True(finding.IsHeuristic);
                Assert.Equal(OfficeDiagnosticSeverity.Warning, finding.Severity);
            });
            Assert.StartsWith("Rows 3-4", findings[0].Message);
            Assert.StartsWith("Column C", findings[1].Message);
            Assert.All(Findings(document, OfficeDiagnosticCodes.AccessibilityBlankCellLayout, OfficeAccessibilityPolicyProfile.Strict),
                finding => Assert.Equal(OfficeDiagnosticSeverity.Warning, finding.Severity));
        }

        [Fact]
        public void StrictProfileRequiresWorkbookTitle() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").Cell(1, 1).Value("Value");

            Assert.Empty(Findings(document, OfficeDiagnosticCodes.AccessibilityMissingDocumentTitle));
            OfficeAccessibilityFinding finding = Assert.Single(Findings(document, OfficeDiagnosticCodes.AccessibilityMissingDocumentTitle, OfficeAccessibilityPolicyProfile.Strict));
            Assert.Equal("Workbook", finding.Location);
            document.Properties.Title = "Data";
            Assert.Empty(Findings(document, OfficeDiagnosticCodes.AccessibilityMissingDocumentTitle, OfficeAccessibilityPolicyProfile.Strict));
        }

        [Fact]
        public void QuotedSheetNamesAppearInLocations() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Q1 Sales");
            sheet.Cell(1, 1).Value("Total");
            sheet.Range("A1:B1").Merge();

            Assert.Equal("'Q1 Sales'!A1:B1", Assert.Single(Findings(document, OfficeDiagnosticCodes.AccessibilityMergedCells)).Location);
        }

        private static List<OfficeAccessibilityFinding> Findings(ExcelDocument document, string code,
            OfficeAccessibilityPolicyProfile profile = OfficeAccessibilityPolicyProfile.Default, ExcelAccessibilityOptions? options = null) =>
            document.InspectAccessibility(options ?? ExcelAccessibilityOptions.ForProfile(profile)).Findings
                .Where(finding => finding.Code == code).ToList();

        private static void WriteBlock(ExcelSheet sheet, int firstRow, int rows, int columns, int firstColumn = 1) {
            for (int row = firstRow; row < firstRow + rows; row++) {
                for (int column = firstColumn; column < firstColumn + columns; column++) {
                    sheet.Cell(row, column).Value("R" + row + "C" + column);
                }
            }
        }

        private static byte[] Png() {
            var image = new OfficeRasterImage(2, 2, OfficeColor.Transparent);
            image.Fill(OfficeColor.Blue);
            return OfficePngWriter.Encode(image);
        }
    }
}
