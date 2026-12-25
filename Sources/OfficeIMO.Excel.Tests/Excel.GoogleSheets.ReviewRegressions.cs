using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.GoogleSheets;
using System.Globalization;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_GoogleSheetsBatch_SizesGridForDimensionsAndProtectionExceptions() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsMetadataGridSizing.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.RowHeight(2000, OfficeIMO.OfficeLength.Points(24));
                sheet.ColumnWidth(28, ExcelColumnWidth.Characters(16));
                sheet.Protect();
                var options = new GoogleSheetsSaveOptions();
                options.Protection.UnprotectedRangesBySheet["Data"] = new List<string> { "A1:A2100" };

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document, options);

                GoogleSheetsAddSheetRequest addSheet = Assert.Single(
                    batch.Requests.OfType<GoogleSheetsAddSheetRequest>(),
                    request => request.SheetName == "Data");
                Assert.Equal(2100, addSheet.RowCount);
                Assert.Equal(28, addSheet.ColumnCount);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_SizesGridsForFiltersConditionalFormatsAndChartAnchors() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsAdvancedMetadataGridSizing.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet filters = document.AddSheet("Filters");
                filters.Range("A1:AA2001").AutoFilter();

                ExcelSheet conditional = document.AddSheet("Conditional");
                conditional.Range("B2:AB2002").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "10");

                ExcelSheet charts = document.AddSheet("Charts");
                charts.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Sales", new[] { 1d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 2003, Column = 29 });

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);

                GoogleSheetsAddSheetRequest filterSheet = Assert.Single(batch.Requests.OfType<GoogleSheetsAddSheetRequest>(), request => request.SheetName == "Filters");
                Assert.Equal(2001, filterSheet.RowCount);
                Assert.Equal(27, filterSheet.ColumnCount);

                GoogleSheetsAddSheetRequest conditionalSheet = Assert.Single(batch.Requests.OfType<GoogleSheetsAddSheetRequest>(), request => request.SheetName == "Conditional");
                Assert.Equal(2002, conditionalSheet.RowCount);
                Assert.Equal(28, conditionalSheet.ColumnCount);

                GoogleSheetsAddSheetRequest chartSheet = Assert.Single(batch.Requests.OfType<GoogleSheetsAddSheetRequest>(), request => request.SheetName == "Charts");
                Assert.Equal(2003, chartSheet.RowCount);
                Assert.Equal(29, chartSheet.ColumnCount);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_AnchorsDuplicateAndUniqueCountRanges() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsCountIfRanges.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Range("A2:A100").ConditionalFormat().DuplicateValues();
                sheet.Range("B2:B100").ConditionalFormat().UniqueValues();

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);
                GoogleSheetsAddConditionalFormatRuleRequest[] rules = batch.Requests
                    .OfType<GoogleSheetsAddConditionalFormatRuleRequest>()
                    .ToArray();

                Assert.Contains(rules, rule => Assert.Single(rule.Values) == "=COUNTIF($A$2:$A$100,A2)>1");
                Assert.Contains(rules, rule => Assert.Single(rule.Values) == "=COUNTIF($B$2:$B$100,B2)=1");
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_HonorsWorkbookDateSystemForValidationDates() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheets1904Validation.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                document.DateSystem = ExcelDateSystem.NineteenFour;
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Range("A1:A2").Validation().Date(ExcelDataValidationOperator.Between, new DateTime(2024, 1, 1), new DateTime(2024, 12, 31));

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);

                GoogleSheetsSetDataValidationRequest validation = Assert.Single(
                    batch.Requests.OfType<GoogleSheetsSetDataValidationRequest>());
                Assert.Equal(new[] { "2024-01-01", "2024-12-31" }, validation.Rule.Values);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsCheckpoint_SeparatesSameNamedSheetScopedRanges() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsScopedNameHashes.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet north = document.AddSheet("North");
                ExcelSheet south = document.AddSheet("South");
                north.SetNamedRange("LocalData", "A1:A2", save: false);
                south.SetNamedRange("LocalData", "B1:B2", save: false);

                GoogleSheetsSyncCheckpoint checkpoint = GoogleSheetsDiffPlanner.CreateCheckpoint(document);

                Assert.Contains("name/sheet/North/LocalData", checkpoint.ContentHashes.Keys);
                Assert.Contains("name/sheet/South/LocalData", checkpoint.ContentHashes.Keys);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsCheckpoint_HashesAreStableAcrossCultures() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsCultureCheckpoint.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value(0.1D);
                sheet.RowHeight(1, OfficeIMO.OfficeLength.Points(1.23D));
                sheet.ColumnWidth(1, ExcelColumnWidth.Characters(16.25D));
                ExcelCellInfo cell = Assert.Single(Assert.Single(document.Inspect().Worksheets).Cells);
                Assert.Equal("0.10000000000000001", Assert.IsType<double>(cell.Value).ToString("G17", CultureInfo.InvariantCulture));
                CultureInfo previousCulture = CultureInfo.CurrentCulture;
                try {
                    CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
                    GoogleSheetsSyncCheckpoint baseline = GoogleSheetsDiffPlanner.CreateCheckpoint(document);
                    CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("fr-FR");
                    GoogleSheetsSyncCheckpoint switched = GoogleSheetsDiffPlanner.CreateCheckpoint(document);

                    Assert.Equal(2, baseline.HashFormatVersion);
                    Assert.Equal("54FDC6DAFE0DA0B1EE27C4ED657A18B346C80EF593E46AAC8C2F5EFC7C060852",
                        baseline.ContentHashes["sheet/Data/row/1"]);
                    Assert.Equal("FE912B2A926843BA76874EB9CEE27777B0EE1C80A63143C5B9C84D052AF05F47",
                        baseline.ContentHashes["sheet/Data/cell/1:1"]);
                    Assert.Equal(baseline.HashFormatVersion, switched.HashFormatVersion);
                    Assert.Equal(baseline.ContentHashes.Count, switched.ContentHashes.Count);
                    foreach (KeyValuePair<string, string> pair in baseline.ContentHashes) {
                        Assert.Equal(pair.Value, switched.ContentHashes[pair.Key]);
                    }
                } finally {
                    CultureInfo.CurrentCulture = previousCulture;
                }
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsCheckpoint_HashesSupportedCellFormattingAndHyperlinks() {
            string CellHash(Action<ExcelSheet>? configure = null) {
                string path = Path.Combine(_directoryWithFiles, $"GoogleSheetsCellHash-{Guid.NewGuid():N}.xlsx");
                try {
                    using var document = ExcelDocument.Create(path);
                    ExcelSheet sheet = document.AddSheet("Data");
                    sheet.Cell(1, 1).Value("Value");
                    configure?.Invoke(sheet);
                    return GoogleSheetsDiffPlanner.CreateCheckpoint(document).ContentHashes["sheet/Data/cell/1:1"];
                } finally {
                    if (File.Exists(path)) File.Delete(path);
                }
            }

            string baseline = CellHash();

            Assert.NotEqual(baseline, CellHash(sheet => sheet.Cell(1, 1).Bold()));
            Assert.NotEqual(baseline, CellHash(sheet => sheet.Cell(1, 1).Italic()));
            Assert.NotEqual(baseline, CellHash(sheet => sheet.Cell(1, 1).FontSize(global::OfficeIMO.OfficeLength.Points(18))));
            Assert.NotEqual(baseline, CellHash(sheet => sheet.Cell(1, 1).HorizontalAlignment(ExcelHorizontalAlignment.Center)));
            Assert.NotEqual(baseline, CellHash(sheet => sheet.Cell(1, 1).Border(ExcelBorderStyle.Medium, global::OfficeIMO.OfficeColor.Parse("#FF0000"))));
            Assert.NotEqual(baseline, CellHash(sheet => sheet.Range(1, 1, 1, 1).WrapText()));
            Assert.NotEqual(baseline, CellHash(sheet => sheet.SetHyperlink(1, 1, "https://example.test/", display: "Value", style: false)));
        }

        [Fact]
        public void Test_GoogleSheetsCheckpoint_HashesWorksheetTabColor() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsTabColorHash.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                GoogleSheetsSyncCheckpoint baseline = GoogleSheetsDiffPlanner.CreateCheckpoint(document);

                sheet.TabColor(global::OfficeIMO.OfficeColor.Parse("#336699"));
                GoogleSheetsSyncCheckpoint colored = GoogleSheetsDiffPlanner.CreateCheckpoint(document);

                Assert.NotEqual(baseline.ContentHashes["sheet/Data"], colored.ContentHashes["sheet/Data"]);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsCheckpoint_HashesSupportedConditionalFormats() {
            string RuleHash(string threshold, string fillColor) {
                string path = Path.Combine(_directoryWithFiles, $"GoogleSheetsConditionalHash-{Guid.NewGuid():N}.xlsx");
                try {
                    using var document = ExcelDocument.Create(path);
                    ExcelSheet sheet = document.AddSheet("Data");
                    sheet.Range("A1:A10").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, threshold, fillColor: global::OfficeIMO.OfficeColor.Parse(fillColor, OfficeColorSyntax.Hex));
                    return GoogleSheetsDiffPlanner.CreateCheckpoint(document).ContentHashes["sheet/Data/conditionalFormat/0"];
                } finally {
                    if (File.Exists(path)) File.Delete(path);
                }
            }

            string baseline = RuleHash("10", "C6EFCE");
            Assert.NotEqual(baseline, RuleHash("20", "C6EFCE"));
            Assert.NotEqual(baseline, RuleHash("10", "FFC7CE"));
        }

        [Fact]
        public void Test_GoogleSheetsCheckpoint_HashesSupportedWorksheetAndTableFilters() {
            GoogleSheetsSyncCheckpoint FilterCheckpoint(string range, string visibleValue) {
                string path = Path.Combine(_directoryWithFiles, $"GoogleSheetsFilterHash-{Guid.NewGuid():N}.xlsx");
                try {
                    using var document = ExcelDocument.Create(path);
                    ExcelSheet sheet = document.AddSheet("Data");
                    sheet.Cell(1, 1).Value("Region");
                    sheet.Cell(2, 1).Value("North");
                    sheet.Cell(3, 1).Value("South");
                    sheet.Cell(1, 3).Value("Name");
                    sheet.Cell(1, 4).Value("Value");
                    sheet.Cell(2, 3).Value("A");
                    sheet.Cell(2, 4).Value(1d);
                    sheet.Cell(3, 3).Value("B");
                    sheet.Cell(3, 4).Value(2d);
                    sheet.Range(range).AutoFilter().Column(0).Equals(new[] { visibleValue });
                    sheet.AddTable("C1:D3", name: "DataTable", includeAutoFilter: true);
                    return GoogleSheetsDiffPlanner.CreateCheckpoint(document);
                } finally {
                    if (File.Exists(path)) File.Delete(path);
                }
            }

            GoogleSheetsSyncCheckpoint baseline = FilterCheckpoint("A1:A3", "North");
            GoogleSheetsSyncCheckpoint changedRange = FilterCheckpoint("A1:B3", "North");
            GoogleSheetsSyncCheckpoint changedCriteria = FilterCheckpoint("A1:A3", "South");

            Assert.Contains("sheet/Data/filter/basic", baseline.ContentHashes.Keys);
            Assert.Contains("sheet/Data/filter/view/0", baseline.ContentHashes.Keys);
            Assert.NotEqual(baseline.ContentHashes["sheet/Data/filter/basic"], changedRange.ContentHashes["sheet/Data/filter/basic"]);
            Assert.NotEqual(baseline.ContentHashes["sheet/Data/filter/basic"], changedCriteria.ContentHashes["sheet/Data/filter/basic"]);
        }

        [Fact]
        public void Test_GoogleSheetsCheckpoint_HashesSupportedDimensionsAndValidationRules() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsMetadataHashes.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.RowHeight(2, OfficeIMO.OfficeLength.Points(20));
                sheet.ColumnWidth(3, ExcelColumnWidth.Characters(12));
                sheet.Range("A1:A2").Validation().Date(ExcelDataValidationOperator.Between, new DateTime(2024, 1, 1), new DateTime(2024, 12, 31));

                GoogleSheetsSyncCheckpoint baseline = GoogleSheetsDiffPlanner.CreateCheckpoint(document);
                string rowPath = "sheet/Data/row/2";
                string columnPath = "sheet/Data/column/3:3";
                string validationPath = "sheet/Data/validation/0";

                sheet.RowHeight(2, OfficeIMO.OfficeLength.Points(24));
                GoogleSheetsSyncCheckpoint resizedRow = GoogleSheetsDiffPlanner.CreateCheckpoint(document);
                Assert.NotEqual(baseline.ContentHashes[rowPath], resizedRow.ContentHashes[rowPath]);

                sheet.RowHidden(2, true);
                GoogleSheetsSyncCheckpoint hiddenRow = GoogleSheetsDiffPlanner.CreateCheckpoint(document);
                Assert.NotEqual(resizedRow.ContentHashes[rowPath], hiddenRow.ContentHashes[rowPath]);

                sheet.RowOutline(2, 1);
                GoogleSheetsSyncCheckpoint outlinedRow = GoogleSheetsDiffPlanner.CreateCheckpoint(document);
                Assert.NotEqual(hiddenRow.ContentHashes[rowPath], outlinedRow.ContentHashes[rowPath]);

                sheet.ColumnWidth(3, ExcelColumnWidth.Characters(18));
                GoogleSheetsSyncCheckpoint resizedColumn = GoogleSheetsDiffPlanner.CreateCheckpoint(document);
                Assert.NotEqual(baseline.ContentHashes[columnPath], resizedColumn.ContentHashes[columnPath]);

                sheet.ColumnHidden(3, true);
                GoogleSheetsSyncCheckpoint hiddenColumn = GoogleSheetsDiffPlanner.CreateCheckpoint(document);
                Assert.NotEqual(resizedColumn.ContentHashes[columnPath], hiddenColumn.ContentHashes[columnPath]);

                sheet.ColumnOutline(3, 1);
                GoogleSheetsSyncCheckpoint outlinedColumn = GoogleSheetsDiffPlanner.CreateCheckpoint(document);
                Assert.NotEqual(hiddenColumn.ContentHashes[columnPath], outlinedColumn.ContentHashes[columnPath]);

                string alternatePath = Path.Combine(_directoryWithFiles, "GoogleSheetsAlternateValidationHash.xlsx");
                try {
                    using var alternate = ExcelDocument.Create(alternatePath);
                    ExcelSheet alternateSheet = alternate.AddSheet("Data");
                    alternateSheet.RowHeight(2, OfficeIMO.OfficeLength.Points(20));
                    alternateSheet.ColumnWidth(3, ExcelColumnWidth.Characters(12));
                    alternateSheet.Range("A1:A2").Validation().Date(ExcelDataValidationOperator.Between, new DateTime(2024, 1, 1), new DateTime(2025, 12, 31));
                    GoogleSheetsSyncCheckpoint alternateValidation = GoogleSheetsDiffPlanner.CreateCheckpoint(alternate);
                    Assert.NotEqual(baseline.ContentHashes[validationPath], alternateValidation.ContentHashes[validationPath]);
                } finally {
                    if (File.Exists(alternatePath)) File.Delete(alternatePath);
                }
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsPivot_UsesOnlyHeadersInsideSourceRange()
        {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsPivotSourceHeaders.xlsx");
            try
            {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Region");
                sheet.Cell(1, 3).Value("Region");
                sheet.Cell(1, 4).Value("Value");
                sheet.Cell(2, 3).Value("North");
                sheet.Cell(2, 4).Value(10d);
                sheet.Cell(3, 3).Value("South");
                sheet.Cell(3, 4).Value(20d);
                sheet.AddPivotTable("C1:D3", "AA2000", options: new ExcelPivotTableOptions { Name = "ScopedHeaders", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Value", ExcelPivotDataFunction.Sum, "Total") } });
                GoogleSheetsBatch batch = document.BuildGoogleSheetsBatch();
                GoogleSheetsAddPivotTableRequest pivot = Assert.Single(batch.Requests.OfType<GoogleSheetsAddPivotTableRequest>());
                Assert.Equal(0, Assert.Single(pivot.Rows).SourceColumnOffset);
                Assert.Equal(1, Assert.Single(pivot.Values).SourceColumnOffset);
                GoogleSheetsAddSheetRequest addSheet = Assert.Single(batch.Requests.OfType<GoogleSheetsAddSheetRequest>(), request => request.SheetName == "Data");
                Assert.True(addSheet.RowCount >= 2000);
                Assert.True(addSheet.ColumnCount >= 27);
            }
            finally
            {
                if (File.Exists(path))
                    File.Delete(path);
            }
        }

        [Fact]
        public void GoogleSheetsGridFollowsContentWhenFormattingCoversEveryColumn() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Value");
            sheet.Cell(3, 28).Value("Last");
            for (int column = 1; column <= 40; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(16));
            sheet.Range("B2:B1048576").Validation().List("one", "two");
            using ExcelDocument source = LoadWithColumns(document,
                "<col min=\"1\" max=\"40\" width=\"16\" customWidth=\"1\"/><col min=\"41\" max=\"16384\" width=\"9\" hidden=\"1\" outlineLevel=\"1\" customWidth=\"1\"/>");

            GoogleSheetsBatch batch = source.BuildGoogleSheetsBatch();

            GoogleSheetsAddSheetRequest grid = Assert.Single(batch.Requests.OfType<GoogleSheetsAddSheetRequest>());
            Assert.Equal((1000, 28), (grid.RowCount, grid.ColumnCount));
            GoogleSheetsUpdateDimensionPropertiesRequest width = Assert.Single(
                batch.Requests.OfType<GoogleSheetsUpdateDimensionPropertiesRequest>(),
                request => request.DimensionKind == GoogleSheetsDimensionKind.Columns);
            Assert.Equal((0, 28), (width.StartIndex, width.EndIndexExclusive));
            Assert.Empty(batch.Requests.OfType<GoogleSheetsAddDimensionGroupRequest>());
            GoogleSheetsApiGridRangePayload validation = Assert.Single(
                GoogleSheetsApiPayloadBuilder.BuildBatchUpdatePayload(batch).Requests,
                request => request.SetDataValidation != null).SetDataValidation!.Range;
            Assert.Equal(1, validation.StartRowIndex);
            Assert.Null(validation.EndRowIndex);
            Assert.Equal(2, validation.EndColumnIndex);
        }

        [Fact]
        public void GoogleSheetsGridIncludesCellsThatRulesAndFiltersTarget() {
            using var document = ExcelDocument.Create();
            ExcelSheet rules = document.AddSheet("Rules");
            rules.Cell(1, 1).Value("Value");
            rules.Range("AB1500").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 10);
            ExcelSheet filtered = document.AddSheet("Filtered");
            filtered.Cell(1, 1).Value("Header");
            filtered.Cell(2, 1).Value("Keep");
            filtered.Cell(3, 1).Value("Hide");
            filtered.Range("A1:XFD1048576").AutoFilter().Column(0).Equals("Keep");
            filtered.Range("A1:XFD1048576").AutoFilter().Column(29).GreaterThanOrEqual(1);

            GoogleSheetsBatch batch = document.BuildGoogleSheetsBatch();

            Assert.Equal(new[] { ("Rules", 1500, 28), ("Filtered", 1000, 30) },
                batch.Requests.OfType<GoogleSheetsAddSheetRequest>().Select(grid => (grid.SheetName, grid.RowCount, grid.ColumnCount)));
            GoogleSheetsSetBasicFilterRequest filter = Assert.Single(batch.Requests.OfType<GoogleSheetsSetBasicFilterRequest>());
            Assert.Equal(new[] { "", "Hide" }, filter.Criteria.Single(column => column.ColumnId == 0).HiddenValues);
            Assert.Contains(filter.Criteria, column => column.ColumnId == 29);
        }

        [Fact]
        public void GoogleSheetsGridKeepsLimitForUsedCells() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(20, 16384).Value("Last column");

            GoogleSheetsAddSheetRequest grid = Assert.Single(
                document.BuildGoogleSheetsBatch().Requests.OfType<GoogleSheetsAddSheetRequest>());
            Assert.Equal((20, 16384), (grid.RowCount, grid.ColumnCount));

            sheet.AddComment(500, 16384, "On an empty cell below the used range", author: "Tester", initials: "TT");
            grid = Assert.Single(document.BuildGoogleSheetsBatch().Requests.OfType<GoogleSheetsAddSheetRequest>());
            Assert.Equal((500, 16384), (grid.RowCount, grid.ColumnCount));

            sheet.Cell(1000, 1).Value("Too many rows for that width");
            Assert.Throws<NotSupportedException>(() => document.BuildGoogleSheetsBatch());
        }

        private static ExcelDocument LoadWithColumns(ExcelDocument document, string columns) {
            var package = new MemoryStream();
            document.Save(package);
            using (var archive = new System.IO.Compression.ZipArchive(package, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
                System.IO.Compression.ZipArchiveEntry entry = archive.GetEntry("xl/worksheets/sheet1.xml")!;
                string xml;
                using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
                entry.Delete();
                string replaced = System.Text.RegularExpressions.Regex.Replace(xml, "<(\\w+:)?cols>.*?</(\\w+:)?cols>",
                    "<cols xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" + columns + "</cols>");
                Assert.NotEqual(xml, replaced);
                using var writer = new StreamWriter(archive.CreateEntry("xl/worksheets/sheet1.xml").Open());
                writer.Write(replaced);
            }
            package.Position = 0;
            return ExcelDocument.Load(package);
        }
    }
}
