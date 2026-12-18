using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Utilities;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void ComplexWorkbookMaintainsCellOrderAndPackageIntegrity() {
            string filePath = Path.Combine(_directoryWithFiles, "RepairRegression.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheetNames = new[] {
                    "Overview", "evotec.pl", "evotec.xyz", "Summary", "Matrix",
                    "SPF Providers", "Recommendations", "References", "Index"
                };

                int tableIndex = 1;
                foreach (var name in sheetNames) {
                    var sheet = document.AddSheet(name);
                    SeedWideContent(sheet, name, ref tableIndex);
                }

                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                foreach (var worksheetPart in spreadsheet.WorkbookPart!.WorksheetParts) {
                    var sheetData = worksheetPart.Worksheet.GetFirstChild<SheetData>();
                    if (sheetData == null) continue;
                    foreach (var row in sheetData.Elements<Row>()) {
                        int previousColumn = 0;
                        foreach (var cell in row.Elements<Cell>()) {
                            var reference = cell.CellReference?.Value;
                            if (string.IsNullOrEmpty(reference)) continue;
                            var referenceNonNull = reference!;
                            int current = ColumnIndex(referenceNonNull);
                            Assert.True(current >= previousColumn,
                                $"Row {row.RowIndex} contains out-of-order cell '{reference}'.");
                            previousColumn = current;
                        }
                    }
                }
            }

            var summary = ExcelPackageUtilities.GetContentTypesSummary(filePath);
            Assert.True(summary.HasXmlDefault, "Missing XML default content-type override.");
            Assert.Equal("application/xml", summary.XmlDefaultContentType, ignoreCase: true);
            Assert.Equal(1, summary.XmlDefaultCount);
            Assert.True(summary.HasWorkbookOverride, "Workbook override entry is missing.");
            Assert.Equal("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                summary.WorkbookContentType, ignoreCase: true);

            Assert.False(ExcelPackageUtilities.NormalizeContentTypes(filePath),
                "Content types should already be normalized after save.");

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void MixedFeatureWorkbookValidatesWithoutRepairSignals()
        {
            string filePath = Path.Combine(_directoryWithFiles, "RepairRegression.MixedFeatures.xlsx");
            string logoPath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            using (var document = ExcelDocument.Create(filePath))
            {
                var summary = document.AddSheet("Summary");
                summary.Cell(1, 1).Value("Label");
                summary.Cell(1, 2).Value("Value");
                summary.Cell(2, 1).Value("Status");
                summary.Cell(2, 2).Value("Open");
                summary.AddComment(2, 2, "Line 1\nLine 2", author: "Tester", initials: "TT");
                summary.SetHyperlink(3, 1, "https://example.org", display: "Example");
                summary.SetInternalLink(4, 1, "'Summary'!A1", display: "Back to top");
                summary.PageSetup.Header.Center.Text = "Repair Regression";
                summary.PageSetup.Header.Right.Text = "Page &P of &N";
                if (File.Exists(logoPath))
                {
                    summary.PageSetup.Header.Center.Image(File.ReadAllBytes(logoPath), width: OfficeLength.Points(96), height: OfficeLength.Points(32));
                }

                var data = document.AddSheet("Data");
                data.Cell(1, 1).Value("Category");
                data.Cell(1, 2).Value("Amount");
                data.Cell(1, 3).Value("Trend1");
                data.Cell(1, 4).Value("Trend2");
                data.Cell(2, 1).Value("A");
                data.Cell(2, 2).Value(10);
                data.Cell(2, 3).Value(3d);
                data.Cell(2, 4).Value(5d);
                data.Cell(3, 1).Value("B");
                data.Cell(3, 2).Value(20);
                data.Cell(3, 3).Value(4d);
                data.Cell(3, 4).Value(6d);
                data.Cell(4, 1).Value("A");
                data.Cell(4, 2).Value(15);
                data.Cell(4, 3).Value(5d);
                data.Cell(4, 4).Value(7d);
                data.Range("A1:D4").AutoFilter();
                data.AddTable("A1:D4", hasHeaderRow: true, name: "DataTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium9, includeAutoFilter: true);
                data.AddSparklines("C2:D4", "E2:E4", displayMarkers: true, seriesColor: OfficeIMO.OfficeColor.Parse("#FF0000"));
                data.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 7, Column = 1, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220) });
                data.AddPivotTable("A1:B4", "G2", options: new ExcelPivotTableOptions { Name = "DataPivot" });
                document.Save(filePath, new ExcelSaveOptions { SafePreflight = true, SafeRepairDefinedNames = true, ValidatePackage = true });
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void SafeRepairDefinedNames_RemovesMalformedWorkbookNames() {
            string filePath = Path.Combine(_directoryWithFiles, "RepairRegression.DefinedNames.xlsx");

            using (var original = ExcelDocument.Create()) {
                original.AddSheet("Data");
                using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                    var workbook = package.WorkbookPart!.Workbook;
                    workbook.DefinedNames = new DefinedNames(
                        new DefinedName { Name = "DupName", Text = "'Data'!$A$1" },
                        new DefinedName { Name = "DupName", Text = "'Data'!$A$2" },
                        new DefinedName { Name = "BrokenRef", Text = "#REF!" },
                        new DefinedName { Name = "_xlnm.Print_Area", LocalSheetId = 0U, Text = "'Missing'!$A$1:$A$2" }
                    );
                    workbook.Save();
                });

                document.Save(filePath, new ExcelSaveOptions {
                    SafePreflight = true,
                    SafeRepairDefinedNames = true,
                    ValidatePackage = true
                });
            }

            using (var package = SpreadsheetDocument.Open(filePath, false)) {
                var names = package.WorkbookPart!.Workbook.DefinedNames!.Elements<DefinedName>().ToList();
                Assert.Single(names);
                Assert.Equal("DupName", names[0].Name?.Value);
                Assert.Equal("'Data'!$A$1", names[0].Text);
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void WrapCellsWithWidthPinsColumnDuringAutoFit() {
            string filePath = Path.Combine(_directoryWithFiles, "WrapWidth.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("ID");
                sheet.Cell(1, 2).Value("Description");
                for (int r = 2; r <= 6; r++) {
                    sheet.Cell(r, 1).Value($"Row {r}");
                    sheet.Cell(r, 2).Value("Wrapped column should stay narrow even when auto-fit runs on neighbours.");
                }

                sheet.Range(2, 2, 6, 2).WrapText(); sheet.ColumnWidth(2, ExcelColumnWidth.Characters(24));
                sheet.AutoFitColumnsFor(new[] { 1 });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                double? wrappedWidth = GetColumnWidth(wsPart, 2);
                Assert.True(wrappedWidth.HasValue);
                Assert.InRange(wrappedWidth!.Value, 23.5, 24.5);

                double? autoWidth = GetColumnWidth(wsPart, 1);
                Assert.True(autoWidth.HasValue);
                Assert.NotEqual(wrappedWidth.Value, autoWidth.Value);
            }
        }

        [Fact]
        public void ColumnSizingPinsWrappedAndAutoFitsOthers()
        {
            string filePath = Path.Combine(_directoryWithFiles, "ColumnSizing.WrapAutoFit.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                var composer = document.AddSheet("Report").Report();
                var sheet = composer.Sheet;
                sheet.Cell(1, 1).Value("Wrap");
                sheet.Cell(1, 2).Value("Auto");
                for (int r = 2; r <= 10; r++)
                {
                    sheet.Cell(r, 1).Value("Long wrapped content that should stay constrained.");
                    sheet.Cell(r, 2).Value("Extremely long value that benefits from auto-fitting to show full content without manual width tweaks.");
                }

                composer.ApplyColumnSizing("A1:B10", opts =>
                {
                    opts.WrapHeaders.Add("Wrap");
                    opts.WrapWidth = ExcelColumnWidth.Characters(22);
                    opts.AutoFitHeaders.Add("Auto");
                });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                double? wrapWidth = GetColumnWidth(wsPart, 1);
                double? autoWidth = GetColumnWidth(wsPart, 2);
                Assert.True(wrapWidth.HasValue && autoWidth.HasValue);
                Assert.InRange(wrapWidth!.Value, 21.5, 22.5);
                Assert.True(autoWidth!.Value > wrapWidth.Value + 2, "Auto-fit column should be wider than the pinned wrap column.");
            }
        }

        private static double? GetColumnWidth(WorksheetPart part, int columnIndex)
        {
            var columns = part.Worksheet.GetFirstChild<Columns>();
            if (columns == null) return null;
            foreach (var column in columns.Elements<Column>())
            {
                uint min = column.Min?.Value ?? 0;
                uint max = column.Max?.Value ?? 0;
                if (columnIndex >= min && columnIndex <= max)
                {
                    return column.Width?.Value;
                }
            }
            return null;
        }

        private static void SeedWideContent(ExcelSheet sheet, string label, ref int tableIndex) {
            // Intentionally write cells out of order across the alphabet boundary to exercise ordering logic.
            sheet.Cell(1, 1).Value($"{label} Report");
            sheet.Cell(1, 27).Value("AA marker");
            sheet.Cell(1, 28).Value("AB marker");
            sheet.Cell(1, 53).Value("BA marker");
            sheet.Cell(1, 19).Value("S marker");
            sheet.Cell(9, 15).Value("Detail O9");
            sheet.Cell(9, 29).Value("Detail AC9");

            var safeLabel = label.Replace(' ', '_');
            AddTable(sheet, 11, 1, 4, 11, $"{safeLabel}_Primary_{tableIndex++}");
            AddTable(sheet, 20, 1, 5, 4, $"{safeLabel}_Summary_{tableIndex++}");
        }

        private static void AddTable(ExcelSheet sheet, int startRow, int startColumn, int rows, int columns, string tableName) {
            for (int c = 0; c < columns; c++) {
                sheet.Cell(startRow, startColumn + c).Value($"Header {c + 1}");
            }

            for (int r = 1; r < rows; r++) {
                for (int c = 0; c < columns; c++) {
                    sheet.Cell(startRow + r, startColumn + c).Value($"R{r}C{c}");
                }
            }

            string startColumnName = ColumnName(startColumn);
            string endColumnName = ColumnName(startColumn + columns - 1);
            string address = $"{startColumnName}{startRow}:{endColumnName}{startRow + rows - 1}";
            sheet.AddTable(address, hasHeaderRow: true, tableName, OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium9);
        }

        private static int ColumnIndex(string reference) {
            int result = 0;
            foreach (char ch in reference) {
                if (char.IsLetter(ch)) {
                    result = result * 26 + (char.ToUpperInvariant(ch) - 'A' + 1);
                } else {
                    break;
                }
            }
            return result;
        }

        private static string ColumnName(int columnIndex) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(columnIndex);
            int dividend = columnIndex;
            var name = new System.Text.StringBuilder();
            while (dividend > 0) {
                int modulo = (dividend - 1) % 26;
                name.Insert(0, (char)('A' + modulo));
                dividend = (dividend - modulo) / 26;
            }
            return name.ToString();
        }
    }
}