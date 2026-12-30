using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.GoogleSheets;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_GoogleSheetsBatch_CompilesRichTextConditionalFormattingAndOutlines() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsAdvancedCells.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).RichText(new[] {
                    new ExcelRichTextRun("Bold") { Bold = true, Color = global::OfficeIMO.OfficeColor.FromRgba(0x11, 0x22, 0x33, 0xFF) },
                    new ExcelRichTextRun(" plain"),
                });
                sheet.Cell(2, 1).Value(12);
                sheet.Range("A2:A5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "10", fillColor: global::OfficeIMO.OfficeColor.FromRgba(0xC6, 0xEF, 0xCE, 0xFF));
                sheet.GroupRows(2, 5, outlineLevel: 1);

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);

                GoogleSheetsUpdateCellsRequest cells = Assert.Single(batch.Requests.OfType<GoogleSheetsUpdateCellsRequest>(), request => request.SheetName == "Data");
                Assert.Equal(2, Assert.Single(cells.Cells, cell => cell.RowIndex == 0).TextFormatRuns.Count);
                GoogleSheetsAddConditionalFormatRuleRequest conditional = Assert.Single(batch.Requests.OfType<GoogleSheetsAddConditionalFormatRuleRequest>());
                Assert.Equal("NUMBER_GREATER", conditional.ConditionType);
                Assert.Contains(batch.Requests.OfType<GoogleSheetsAddDimensionGroupRequest>(), request => request.StartIndex == 1 && request.EndIndexExclusive == 5);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_NormalizesExpressionRulesAndDropsRejectedStyles() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsConditionalExpression.xlsx");
            try {
                using (var document = ExcelDocument.Create(path)) {
                    ExcelSheet sheet = document.AddSheet("Data");
                    sheet.Cell(2, 1).Value(12);
                    sheet.Range("A2:A5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "10", fillColor: global::OfficeIMO.OfficeColor.FromRgba(0xC6, 0xEF, 0xCE, 0xFF));
                    document.Save();
                }

                using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                    WorksheetPart worksheetPart = package.WorkbookPart!.WorksheetParts.Single();
                    ConditionalFormattingRule rule = worksheetPart.Worksheet.Descendants<ConditionalFormattingRule>().Single();
                    rule.Type = ConditionalFormatValues.Expression;
                    rule.Operator = null;
                    rule.Elements<Formula>().Single().Text = "A2>10";

                    Stylesheet stylesheet = package.WorkbookPart.WorkbookStylesPart!.Stylesheet!;
                    DifferentialFormat differential = stylesheet.DifferentialFormats!.Elements<DifferentialFormat>()
                        .ElementAt((int)(rule.FormatId?.Value ?? 0));
                    differential.Font = new Font(
                        new FontName { Val = "Aptos" },
                        new Bold(),
                        new Italic(),
                        new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "FF112233" },
                        new FontSize { Val = 14D },
                        new Underline());
                    differential.Border = new Border(new LeftBorder { Style = BorderStyleValues.Thin });
                    stylesheet.Save();
                    worksheetPart.Worksheet.Save();
                }

                using var reloaded = ExcelDocument.Load(path);
                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(reloaded);
                GoogleSheetsAddConditionalFormatRuleRequest conditional = Assert.Single(batch.Requests.OfType<GoogleSheetsAddConditionalFormatRuleRequest>());

                Assert.Equal("CUSTOM_FORMULA", conditional.ConditionType);
                Assert.Equal("=A2>10", Assert.Single(conditional.Values));
                Assert.True(conditional.Format!.Bold);
                Assert.True(conditional.Format.Italic);
                Assert.False(conditional.Format.Underline);
                Assert.Null(conditional.Format.FontName);
                Assert.Null(conditional.Format.FontSize);
                Assert.Null(conditional.Format.Borders);
                Assert.Contains(batch.Report.Notices, notice => notice.Code == "SHEETS.CONDITIONAL_FORMAT.STYLE_REDUCED");

                GoogleSheetsApiBatchUpdatePayload payload = GoogleSheetsApiPayloadBuilder.BuildBatchUpdatePayload(
                    batch,
                    GoogleSheetsApiPayloadBuilder.BuildSheetIdMap(batch));
                GoogleSheetsApiCellFormatPayload format = Assert.Single(payload.Requests, request => request.AddConditionalFormatRule != null)
                    .AddConditionalFormatRule!.Rule.BooleanRule.Format;
                Assert.Null(format.Borders);
                Assert.Null(format.TextFormat!.Underline);
                Assert.Null(format.TextFormat.FontFamily);
                Assert.Null(format.TextFormat.FontSize);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Theory]
        // References count from B2. The area that starts there comes first, because Google counts from the first range.
        [InlineData("C4:C6 B2:B3", "=B2>1 @ B2:B3+C4:C6")]
        [InlineData("C2 B4", "=C2>1 @ C2", "=B4>1 @ B4")]
        public void Test_GoogleSheetsBatch_KeepsRulesOnSeveralRanges(string areas, params string[] expected) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(1);
            sheet.Range(areas).ConditionalFormat().Formula("B2>1", OfficeColor.Red);
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat { Range = "AZ1 A2000", Type = ExcelConditionalFormatType.ContainsBlanks,
                Formulas = new[] { "LEN(TRIM(A1))=0" }, DifferentialFillColor = OfficeColor.Red });
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat { Range = "D1:D3 D3 F1", Type = ExcelConditionalFormatType.DuplicateValues, DifferentialFillColor = OfficeColor.Red });
            // A rule that is left out needs no cells, and this one would be too large for Google Sheets.
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat { Range = "A1:A2 AZ200000", Type = ExcelConditionalFormatType.ColorScale, ColorScaleColors = new OfficeColor?[] { OfficeColor.Red, OfficeColor.Lime },
                ColorScaleThresholds = new[] {
                    new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Minimum }, new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Maximum },
                } });

            GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);
            GoogleSheetsApiBatchUpdatePayload payload = GoogleSheetsApiPayloadBuilder.BuildBatchUpdatePayload(batch, GoogleSheetsApiPayloadBuilder.BuildSheetIdMap(batch));
            string[] rules = payload.Requests.Where(static request => request.AddConditionalFormatRule != null).Select(static request => request.AddConditionalFormatRule!.Rule)
                .Select(static rule => rule.BooleanRule.Condition.Values?.Single().UserEnteredValue + " @ " + string.Join("+", rule.Ranges.Select(static range => {
                    string first = ExcelA1.CellReference(range.StartRowIndex!.Value + 1, range.StartColumnIndex!.Value + 1), last = ExcelA1.CellReference(range.EndRowIndex!.Value, range.EndColumnIndex!.Value);
                    return first == last ? first : first + ":" + last;
                }))).ToArray();
            Assert.Equal(expected.Concat(new[] { " @ AZ1+A2000", "=COUNTIF($D$1:$D$3,D1)+COUNTIF($F$1,D1)>1 @ D1:D3+F1" }), rules);
            GoogleSheetsAddSheetRequest grid = batch.Requests.OfType<GoogleSheetsAddSheetRequest>().Single(static request => request.SheetName == "Data");
            Assert.True(grid.RowCount >= 2000 && grid.ColumnCount >= 52);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Test_GoogleSheetsBatch_PreservesConditionalStrike(bool strike) {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(1);
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                Range = "A1",
                Type = ExcelConditionalFormatType.CellIs,
                Operator = ExcelConditionalFormattingOperator.GreaterThan,
                Formulas = new[] { "0" },
                DifferentialFontStrikethrough = strike
            });

            GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);
            GoogleSheetsAddConditionalFormatRuleRequest conditional = Assert.Single(
                batch.Requests.OfType<GoogleSheetsAddConditionalFormatRuleRequest>());
            Assert.Equal(strike, conditional.Format!.Strikethrough);
            Assert.True(conditional.Format.StrikethroughSpecified);
            Assert.DoesNotContain(batch.Report.Notices,
                notice => notice.Code == "SHEETS.CONDITIONAL_FORMAT.STYLE_REDUCED");

            GoogleSheetsApiBatchUpdatePayload payload = GoogleSheetsApiPayloadBuilder.BuildBatchUpdatePayload(
                batch, GoogleSheetsApiPayloadBuilder.BuildSheetIdMap(batch));
            GoogleSheetsApiCellFormatPayload format = Assert.Single(payload.Requests,
                request => request.AddConditionalFormatRule != null).AddConditionalFormatRule!.Rule.BooleanRule.Format;
            Assert.Equal(strike, format.TextFormat!.Strikethrough);
            string json = System.Text.Json.JsonSerializer.Serialize(payload,
                GoogleSheetsJsonSerializerContext.Default.GoogleSheetsApiBatchUpdatePayload);
            Assert.Contains("\"strikethrough\":" + (strike ? "true" : "false"), json, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_GoogleSheetsBatch_CompilesSupportedChartThroughHiddenDataRange() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsChart.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Dashboard");
                sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Sales", new[] { 2d, 5d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 4, Title = "Sales" });

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);

                GoogleSheetsAddChartRequest chart = Assert.Single(batch.Requests.OfType<GoogleSheetsAddChartRequest>());
                Assert.Equal("COLUMN", chart.ChartType);
                Assert.Equal("_OfficeIMO_ChartData", chart.DataSheetName);
                Assert.Contains(batch.Requests.OfType<GoogleSheetsAddSheetRequest>(), request => request.SheetName == chart.DataSheetName && request.Hidden);
                Assert.DoesNotContain(batch.Report.Notices, notice => notice.Code == "unsupported-chart");
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_SizesHiddenChartDataGridFromStagedCells() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsLargeChart.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Dashboard");
                string[] categories = Enumerable.Range(1, 1001).Select(index => $"Category {index}").ToArray();
                OfficeSeries[] series = Enumerable.Range(1, 27)
                    .Select(seriesIndex => new OfficeSeries(
                        $"Series {seriesIndex}",
                        Enumerable.Range(1, categories.Length).Select(value => (double)(value + seriesIndex)).ToArray()))
                    .ToArray();
                sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(categories, series), new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 4, Title = "Large chart" });

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);
                GoogleSheetsAddChartRequest chart = Assert.Single(batch.Requests.OfType<GoogleSheetsAddChartRequest>());
                GoogleSheetsAddSheetRequest dataSheet = Assert.Single(
                    batch.Requests.OfType<GoogleSheetsAddSheetRequest>(),
                    request => request.SheetName == chart.DataSheetName);

                Assert.Equal(1002, dataSheet.RowCount);
                Assert.Equal(28, dataSheet.ColumnCount);

                GoogleSheetsApiCreateSpreadsheetPayload payload = GoogleSheetsApiPayloadBuilder.BuildCreateSpreadsheetPayload(batch);
                GoogleSheetsApiGridPropertiesPayload grid = Assert.Single(
                    payload.Sheets,
                    candidate => candidate.Properties.Title == chart.DataSheetName)
                    .Properties.GridProperties;
                Assert.Equal(1002, grid.RowCount);
                Assert.Equal(28, grid.ColumnCount);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_SizesSheetGridFromNamedRanges() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsNamedRangeGrid.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Data");
                document.SetNamedRange("GlobalExtent", "'Data'!A1:AA2001", save: false);
                sheet.SetNamedRange("LocalExtent", "AB1:AB2002", save: false);

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);
                GoogleSheetsAddSheetRequest dataSheet = Assert.Single(
                    batch.Requests.OfType<GoogleSheetsAddSheetRequest>(),
                    request => request.SheetName == "Data");

                Assert.Equal(2002, dataSheet.RowCount);
                Assert.Equal(28, dataSheet.ColumnCount);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_UsesExplicitScatterXValues() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsScatter.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Dashboard");
                sheet.AddChart(OfficeChartType.Scatter, new OfficeChartData(
                        new[] { "1", "4" },
                        new[] { new OfficeSeries("Points", new[] { 10D, 20D }) {
                            XValues = new[] { 1D, 4D },
                            ChartType = OfficeChartType.Scatter,
                            AxisGroup = OfficeChartAxisGroup.Primary
                        } }), new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 4, Title = "Scatter" });

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);

                GoogleSheetsAddChartRequest chart = Assert.Single(batch.Requests.OfType<GoogleSheetsAddChartRequest>());
                Assert.Equal("SCATTER", chart.ChartType);
                Assert.Equal(3, chart.DataRowCount);
                GoogleSheetsUpdateCellsRequest chartData = Assert.Single(
                    batch.Requests.OfType<GoogleSheetsUpdateCellsRequest>(),
                    request => request.SheetName == chart.DataSheetName);
                Assert.Equal(new[] { 1D, 4D }, chartData.Cells
                    .Where(cell => cell.ColumnIndex == 0 && cell.RowIndex > chart.DataStartRowIndex)
                    .OrderBy(cell => cell.RowIndex)
                    .Select(cell => Assert.IsType<double>(cell.Value.Value))
                    .ToArray());
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_SkipsScatterSeriesWithDifferentXDomains() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsScatterDifferentDomains.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Dashboard");
                sheet.AddChart(OfficeChartType.Scatter, new OfficeChartData(
                        new[] { "1", "4" },
                        new[] {
                            new OfficeSeries("First", new[] { 10D, 20D }) {
                                XValues = new[] { 1D, 4D },
                                ChartType = OfficeChartType.Scatter,
                                AxisGroup = OfficeChartAxisGroup.Primary
                            },
                            new OfficeSeries("Second", new[] { 30D, 40D }) {
                                XValues = new[] { 2D, 8D },
                                ChartType = OfficeChartType.Scatter,
                                AxisGroup = OfficeChartAxisGroup.Primary
                            },
                        }), new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 4, Title = "Different domains" });

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);

                Assert.Empty(batch.Requests.OfType<GoogleSheetsAddChartRequest>());
                Assert.Contains(batch.Report.Notices, notice => notice.Code == "sheets-chart-scatter-x-values-unsupported");
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_DetectsMismatchedChartSeriesLengths() {
            var series = new ExcelChartSeries("Sales", new[] { 2d, 5d });
            var data = new ExcelChartData(new[] { "A", "B" }, new[] { series });
            Assert.IsType<List<double>>(series.Values).RemoveAt(1);

            Assert.False(GoogleSheetsBatchCompiler.HasAlignedChartSeries(data, dataRowCount: 2));
        }

        [Fact]
        public void Test_GoogleSheetsBatch_QualifiesSheetScopedNamedRanges() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsNamedRangeScopes.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet north = document.AddSheet("North");
                ExcelSheet south = document.AddSheet("South");
                north.SetNamedRange("LocalData", "A1:A2", save: false);
                south.SetNamedRange("LocalData", "B1:B2", save: false);
                document.SetNamedRange("North_LocalData", "'North'!C1:C2", save: false);

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);
                GoogleSheetsAddNamedRangeRequest[] names = batch.Requests.OfType<GoogleSheetsAddNamedRangeRequest>().ToArray();

                Assert.Equal(3, names.Select(name => name.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count());
                Assert.Contains(names, name => name.SheetName == null && name.Name == "North_LocalData");
                Assert.Contains(names, name => name.SheetName == "North" && name.SourceName == "LocalData" && name.Name == "North_LocalData_2");
                Assert.Contains(names, name => name.SheetName == "South" && name.SourceName == "LocalData" && name.Name == "South_LocalData");
                Assert.Equal(2, batch.Report.Notices.Count(notice => notice.Code == "SHEETS.NAMED_RANGE.QUALIFIED"));
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_UsesUniqueGeneratedChartDataSheetName() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsChartDataCollision.xlsx");
            try {
                using (var document = ExcelDocument.Create(path)) {
                    ExcelSheet dashboard = document.AddSheet("ChartData");
                    dashboard.Cell(1, 1).Value("User content");
                    dashboard.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Sales", new[] { 2d, 5d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 4, Title = "Sales" });
                    document.Save();
                }
                using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                    package.WorkbookPart!.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == "ChartData").Name = "_OfficeIMO_ChartData";
                    package.WorkbookPart.Workbook.Save();
                }
                using var reloaded = ExcelDocument.Load(path);
                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(reloaded);

                GoogleSheetsAddChartRequest chart = Assert.Single(batch.Requests.OfType<GoogleSheetsAddChartRequest>());
                Assert.Equal("_OfficeIMO_ChartData_2", chart.DataSheetName);
                Assert.Contains(batch.Requests.OfType<GoogleSheetsAddSheetRequest>(), request => request.SheetName == "_OfficeIMO_ChartData");
                Assert.Contains(batch.Requests.OfType<GoogleSheetsAddSheetRequest>(), request => request.SheetName == chart.DataSheetName && request.Hidden);
                Assert.Contains(batch.Requests.OfType<GoogleSheetsUpdateCellsRequest>(), request => request.SheetName == "_OfficeIMO_ChartData" && request.Cells.Any(cell => Equals(cell.Value.Value, "User content")));
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsValuesBatch_EscapesLiteralStringsButKeepsFormulas() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsLiteralValues.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("=1+1");
                sheet.Cell(1, 2).Value("00123");
                sheet.Cell(1, 3).Formula("1+1");

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document);
                var ids = GoogleSheetsApiPayloadBuilder.BuildSheetIdMap(batch);
                GoogleSheetsApiBatchUpdateValuesPayload payload = GoogleSheetsApiPayloadBuilder.BuildValuesBatchUpdatePayload(batch, ids, "spreadsheet-1");
                List<object?> values = Assert.Single(payload.Data).Values.Single();

                Assert.Equal("'=1+1", values[0]);
                Assert.Equal("'00123", values[1]);
                Assert.Equal("=1+1", values[2]);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_PreservesSharedStringRichTextRuns() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsSharedStringRichText.xlsx");
            var theme = global::OfficeIMO.OfficeTheme.Default.WithPalette(global::OfficeIMO.OfficeTheme.Default.Palette.With(
                accent1: global::OfficeIMO.OfficeColor.Parse("456789"),
                success: global::OfficeIMO.OfficeColor.Parse("5A7B9C")));
            try {
                using (var document = ExcelDocument.Create(path)) {
                    document.ApplyTheme(theme);
                    ExcelSheet sheet = document.AddSheet("Data");
                    sheet.Cell(1, 1).RichText(new[] {
                        new ExcelRichTextRun("Bold") {
                            Bold = true, Underline = true, Strikethrough = true,
                            FontFamily = "Courier New", FontSize = global::OfficeIMO.OfficeLength.Points(15),
                            Color = global::OfficeIMO.OfficeColor.FromRgba(0x11, 0x22, 0x33, 0x80),
                        },
                        new ExcelRichTextRun(" plain") {
                            Italic = true, FontFamily = "Georgia", FontSize = global::OfficeIMO.OfficeLength.Points(13),
                            Color = global::OfficeIMO.OfficeColor.Accent1,
                        },
                        new ExcelRichTextRun(" status") { Color = global::OfficeIMO.OfficeColor.Success },
                    });
                    document.Save();
                }

                using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                    WorkbookPart workbookPart = package.WorkbookPart!;
                    WorksheetPart worksheetPart = workbookPart.WorksheetParts.Single();
                    Cell cell = worksheetPart.Worksheet.Descendants<Cell>().Single();
                    InlineString inline = Assert.IsType<InlineString>(cell.InlineString);
                    SharedStringTablePart sharedPart = workbookPart.SharedStringTablePart ?? workbookPart.AddNewPart<SharedStringTablePart>();
                    sharedPart.SharedStringTable ??= new SharedStringTable();
                    int sharedIndex = sharedPart.SharedStringTable.Elements<SharedStringItem>().Count();
                    var item = new SharedStringItem();
                    foreach (var child in inline.ChildElements) item.Append(child.CloneNode(true));
                    sharedPart.SharedStringTable.Append(item);
                    cell.InlineString = null;
                    cell.DataType = CellValues.SharedString;
                    cell.CellValue = new CellValue(sharedIndex.ToString(System.Globalization.CultureInfo.InvariantCulture));
                    sharedPart.SharedStringTable.Save();
                    worksheetPart.Worksheet.Save();
                }

                using var reloaded = ExcelDocument.Load(path);
                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(reloaded);
                GoogleSheetsCellData richCell = Assert.Single(batch.Requests.OfType<GoogleSheetsUpdateCellsRequest>().Single(request => request.SheetName == "Data").Cells);

                Assert.Equal(3, richCell.TextFormatRuns.Count);
                GoogleSheetsCellStyle literal = richCell.TextFormatRuns[0].Format;
                Assert.True(literal.Bold);
                Assert.True(literal.Underline);
                Assert.True(literal.Strikethrough);
                Assert.Equal("Courier New", literal.FontName);
                Assert.Equal(15d, literal.FontSize);
                Assert.Equal("80112233", literal.FontColorArgb);
                GoogleSheetsCellStyle themed = richCell.TextFormatRuns[1].Format;
                Assert.True(themed.Italic);
                Assert.Equal("Georgia", themed.FontName);
                Assert.Equal(13d, themed.FontSize);
                Assert.Equal("FF456789", themed.FontColorArgb);
                Assert.Equal("FF5A7B9C", richCell.TextFormatRuns[2].Format.FontColorArgb);
                Assert.Equal(new[] { 0, 4, 10 }, richCell.TextFormatRuns.Select(run => run.StartIndex));

                GoogleSheetsApiBatchUpdatePayload payload = GoogleSheetsApiPayloadBuilder.BuildBatchUpdatePayload(batch);
                var formats = Assert.Single(payload.Requests, request => request.UpdateCells != null)
                    .UpdateCells!.Rows.Single().Values.Single().TextFormatRuns!;
                Assert.Equal("Courier New", formats[0].Format.FontFamily);
                Assert.Equal(15, formats[0].Format.FontSize);
                Assert.True(formats[0].Format.Bold);
                Assert.True(formats[0].Format.Underline);
                Assert.True(formats[0].Format.Strikethrough);
                Assert.Equal(0x11 / 255d, formats[0].Format.ForegroundColor!.Red);
                Assert.Equal(0x22 / 255d, formats[0].Format.ForegroundColor!.Green);
                Assert.Equal(0x33 / 255d, formats[0].Format.ForegroundColor!.Blue);
                Assert.Equal(0x45 / 255d, formats[1].Format.ForegroundColor!.Red);
                Assert.Equal(0x67 / 255d, formats[1].Format.ForegroundColor!.Green);
                Assert.Equal(0x89 / 255d, formats[1].Format.ForegroundColor!.Blue);

                string before = GoogleSheetsDiffPlanner.CreateCheckpoint(reloaded).ContentHashes["sheet/Data/cell/1:1"];
                reloaded.ApplyTheme(theme.WithPalette(theme.Palette.With(accent1: global::OfficeIMO.OfficeColor.Parse("ABCDEF"))));
                Assert.NotEqual(before, GoogleSheetsDiffPlanner.CreateCheckpoint(reloaded).ContentHashes["sheet/Data/cell/1:1"]);
                GoogleSheetsBatch recolored = new GoogleSheetsExporter().BuildBatch(reloaded);
                GoogleSheetsCellData recoloredCell = Assert.Single(recolored.Requests.OfType<GoogleSheetsUpdateCellsRequest>().Single().Cells);
                Assert.Equal("FFABCDEF", recoloredCell.TextFormatRuns[1].Format.FontColorArgb);
                Assert.Equal("80112233", recoloredCell.TextFormatRuns[0].Format.FontColorArgb);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsBatch_CompilesSettingsProtectionAndIdentityMetadata() {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsSettings.xlsx");
            try {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Protected");
                sheet.Cell(1, 1).Value("Value");
                sheet.Protect();
                var options = new GoogleSheetsSaveOptions {
                    Spreadsheet = new GoogleSheetsSpreadsheetOptions { Locale = "pl_PL", TimeZone = "Europe/Warsaw", RecalculationInterval = GoogleSheetsRecalculationInterval.Minute },
                    Protection = new GoogleSheetsProtectionOptions { WarningOnly = true, DomainUsersCanEdit = true },
                    Identity = new GoogleSheetsIdentityOptions { WriteDeveloperMetadata = true },
                };
                options.Protection.EditorEmailAddresses.Add("editor@example.com");
                options.Protection.UnprotectedRangesBySheet["Protected"] = new List<string> { "A1:A2" };

                GoogleSheetsBatch batch = new GoogleSheetsExporter().BuildBatch(document, options);

                GoogleSheetsUpdateSpreadsheetPropertiesRequest properties = Assert.Single(batch.Requests.OfType<GoogleSheetsUpdateSpreadsheetPropertiesRequest>());
                Assert.Equal("Europe/Warsaw", properties.TimeZone);
                GoogleSheetsAddProtectedRangeRequest protection = Assert.Single(batch.Requests.OfType<GoogleSheetsAddProtectedRangeRequest>());
                Assert.True(protection.WarningOnly);
                Assert.Equal("editor@example.com", Assert.Single(protection.EditorEmailAddresses));
                Assert.Equal(2, batch.Requests.OfType<GoogleSheetsDeleteDeveloperMetadataRequest>().Count());
                Assert.Equal(2, batch.Requests.OfType<GoogleSheetsCreateDeveloperMetadataRequest>().Count());
                GoogleSheetsApiBatchUpdatePayload payload = GoogleSheetsApiPayloadBuilder.BuildBatchUpdatePayload(
                    batch,
                    GoogleSheetsApiPayloadBuilder.BuildSheetIdMap(batch));
                GoogleSheetsApiRequestPayload[] metadataPayloads = payload.Requests
                    .Where(request => request.DeleteDeveloperMetadata != null || request.CreateDeveloperMetadata != null)
                    .ToArray();
                Assert.Equal(4, metadataPayloads.Length);
                Assert.Equal("officeimo.source", metadataPayloads[0].DeleteDeveloperMetadata!.DataFilter.DeveloperMetadataLookup.MetadataKey);
                Assert.Equal("SPREADSHEET", metadataPayloads[0].DeleteDeveloperMetadata.DataFilter.DeveloperMetadataLookup.LocationType);
                Assert.Equal("DOCUMENT", metadataPayloads[0].DeleteDeveloperMetadata.DataFilter.DeveloperMetadataLookup.Visibility);
                Assert.Equal("officeimo.source", metadataPayloads[1].CreateDeveloperMetadata!.DeveloperMetadata.MetadataKey);
                Assert.Equal("officeimo.schema", metadataPayloads[2].DeleteDeveloperMetadata!.DataFilter.DeveloperMetadataLookup.MetadataKey);
                Assert.Equal("officeimo.schema", metadataPayloads[3].CreateDeveloperMetadata!.DeveloperMetadata.MetadataKey);
                Assert.Equal(2, payload.Requests.Count(request => request.CreateDeveloperMetadata != null));
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsFeatureMatrix_IsCodeOwnedAndExplicit() {
            Assert.Contains(GoogleSheetsFeatureSupportCatalog.Features, feature => feature.Feature == "Charts" && feature.Export == GoogleSheetsFeatureSupportLevel.Partial);
            Assert.Contains(GoogleSheetsFeatureSupportCatalog.Features, feature => feature.Feature == "Embedded drawings and images" && feature.Export == GoogleSheetsFeatureSupportLevel.Unsupported);
        }

        [Fact]
        public void Test_GoogleSheetsPivot_MapsPopulationAggregatesExactly()
        {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsPopulationPivot.xlsx");
            try
            {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Region");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("North");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(3, 1).Value("South");
                sheet.Cell(3, 2).Value(20d);
                sheet.Cell(4, 1).Value("North");
                sheet.Cell(4, 2).Value(30d);
                sheet.AddPivotTable("A1:B4", "D1", options: new ExcelPivotTableOptions { Name = "PopulationPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Value", ExcelPivotDataFunction.Count, "Non-empty count"), new ExcelPivotDataField("Value", ExcelPivotDataFunction.CountNumbers, "Numeric count"), new ExcelPivotDataField("Value", ExcelPivotDataFunction.StandardDeviationP, "Population SD"), new ExcelPivotDataField("Value", ExcelPivotDataFunction.VarianceP, "Population Variance"), } });
                GoogleSheetsBatch batch = document.BuildGoogleSheetsBatch();
                GoogleSheetsAddPivotTableRequest pivot = Assert.Single(batch.Requests.OfType<GoogleSheetsAddPivotTableRequest>());
                Assert.Equal(new[] { "COUNTA", "COUNT", "STDEVP", "VARP" }, pivot.Values.Select(value => value.SummarizeFunction).ToArray());
            }
            finally
            {
                if (File.Exists(path))
                    File.Delete(path);
            }
        }

        [Fact]
        public void Test_GoogleSheetsPivot_SuppressesCachedOutputWhenNativePivotIsEmitted()
        {
            string path = Path.Combine(_directoryWithFiles, "GoogleSheetsCachedPivot.xlsx");
            try
            {
                using var document = ExcelDocument.Create(path);
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Region");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("North");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(3, 1).Value("South");
                sheet.Cell(3, 2).Value(20d);
                sheet.Cell(1, 4).Value("Cached Region");
                sheet.Cell(1, 5).Value("Cached Total");
                sheet.Cell(2, 4).Value("North");
                sheet.Cell(2, 5).Value(10d);
                sheet.AddPivotTable("A1:B3", "D1", options: new ExcelPivotTableOptions { Name = "CachedPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Value", ExcelPivotDataFunction.Sum, "Total") } });
                GoogleSheetsBatch batch = document.BuildGoogleSheetsBatch();
                GoogleSheetsAddPivotTableRequest pivot = Assert.Single(batch.Requests.OfType<GoogleSheetsAddPivotTableRequest>());
                Assert.Equal(0, pivot.DestinationRowIndex);
                Assert.Equal(3, pivot.DestinationColumnIndex);
                GoogleSheetsUpdateCellsRequest cells = Assert.Single(batch.Requests.OfType<GoogleSheetsUpdateCellsRequest>(), request => request.SheetName == "Data");
                Assert.Contains(cells.Cells, cell => cell.RowIndex == 0 && cell.ColumnIndex == 0 && Equals(cell.Value.Value, "Region"));
                Assert.DoesNotContain(cells.Cells, cell => cell.RowIndex <= 1 && cell.ColumnIndex >= 3 && cell.ColumnIndex <= 4);
            }
            finally
            {
                if (File.Exists(path))
                    File.Delete(path);
            }
        }
    }
}
